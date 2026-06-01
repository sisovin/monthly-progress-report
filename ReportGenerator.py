from __future__ import annotations

import hashlib
import io
import json
import os
import re
from contextlib import closing
from collections import Counter, defaultdict
from copy import deepcopy
from dataclasses import dataclass
from typing import Any, Iterable

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.exceptions import HTTPException
from openpyxl import load_workbook
from pypdf import PdfReader
from pypdf.errors import PdfReadError
from docx import Document
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import ListFlowable, ListItem, Paragraph, SimpleDocTemplate, Spacer

try:
    import pymysql
    from pymysql.cursors import DictCursor
except ImportError:  # pragma: no cover - handled gracefully at runtime
    pymysql = None
    DictCursor = None


DATABASE_BACKEND_EXCEPTIONS = (RuntimeError, ValueError, OSError, KeyError, TypeError, AttributeError)
if pymysql is not None:  # pragma: no branch - simple tuple extension
    DATABASE_BACKEND_EXCEPTIONS = DATABASE_BACKEND_EXCEPTIONS + (pymysql.MySQLError,)


load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
app.secret_key = os.getenv("FLASK_SECRET_KEY", "monthly-progress-report-secret")


MASTER_PLAN_FILES = [
    "FINAL-MASTER-PLAN.xlsx",
    "master_plan.xlsx",
    "Overall-Monthly-Workplan.xlsx",
    "PC-Monthly-Workplan.xlsx",
    "ODM-BTB-Monthly-Workplan.xlsx",
    "ODM-SNKMRS -Monthly-Workplan.xlsx",
    "ODM-THKSPL-Monthly-Workplan.xlsx",
]

DEFAULT_WORKSHEET_PREFERENCE = "Overall-Workplan-June-2026"
DEFAULT_DATA_BACKEND = os.getenv("DATA_BACKEND", "database").strip().lower() or "database"
DIMENSION_NAME_MAX_LENGTH = 700
STATUS_NAME_MAX_LENGTH = 700
DIMENSION_SLUG_MAX_LENGTH = 255

DB_MASTER_PLAN_HEADERS = [
    {"key": "source_file", "label": "Workbook File"},
    {"key": "sheet_name", "label": "Worksheet"},
    {"key": "odm", "label": "ODM"},
    {"key": "output", "label": "Output"},
    {"key": "section", "label": "Section"},
    {"key": "activity", "label": "Activity"},
    {"key": "status", "label": "Status"},
    {"key": "progress_notes", "label": "Progress Notes"},
    {"key": "planned", "label": "Planned"},
    {"key": "actual", "label": "Actual"},
    {"key": "timeline", "label": "Timeline"},
]

MASTER_PLAN_HEADER_HINTS = {
    "no",
    "no.",
    "activity",
    "task",
    "output",
    "pd output",
    "result level",
    "remarks",
    "status",
    "time frame",
    "timeline",
    "expected number",
}

MASTER_PLAN_DEFAULT_PAGE_SIZE = 25
MASTER_PLAN_MAX_PAGE_SIZE = 200

MASTER_PLAN_ROLE_POLICY_FILE_ENV = "MASTER_PLAN_ROLE_POLICY_FILE"
MASTER_PLAN_ROLE_POLICY_JSON_ENV = "MASTER_PLAN_ROLE_POLICY_JSON"
MASTER_PLAN_POLICY_FLAGS = ("canCreate", "canUpdate", "canDelete")

DEFAULT_MASTER_PLAN_ROLE_POLICY = {
    "roles": {
        "viewer": {
            "canCreate": False,
            "canUpdate": False,
            "canDelete": False,
            "label": "Viewer",
        },
        "editor": {
            "canCreate": True,
            "canUpdate": True,
            "canDelete": True,
            "label": "Editor",
        },
        "admin": {
            "canCreate": True,
            "canUpdate": True,
            "canDelete": True,
            "label": "Admin",
        },
    },
    # Use per-file/per-sheet overrides for specific role behavior.
    # "*" can be used for file/sheet wildcard or role wildcard.
    "fileSheetPolicies": [
        {
            "file": "FINAL-MASTER-PLAN.xlsx",
            "sheet": "*",
            "roles": {
                "editor": {
                    "canDelete": False,
                }
            },
        },
        {
            "file": "Overall-Monthly-Workplan.xlsx",
            "sheet": "Overall-Workplan-June-2026",
            "roles": {
                "editor": {
                    "canDelete": False,
                }
            },
        },
    ],
}

DEFAULT_SECTION_ORDER = [
    "Executive Summary",
    "Background and Context",
    "Progress Description by Output and Activity",
    "Key Achievements",
    "Challenges Encountered",
    "Recommendations and Next Steps",
    "Conclusion",
]

HEADER_PATTERNS = {
    "odm": ["odm", "od manager", "manager", "owner", "responsible", "person in charge"],
    "activity": ["activity", "task", "workplan", "action", "description", "intervention"],
    "output": ["output", "sub output", "result area", "component", "category"],
    "status": ["status", "progress", "achievement", "result", "completion"],
    "progress_notes": ["remark", "comments", "note", "narrative", "details", "update"],
    "planned": ["plan", "planned", "target", "june", "month plan"],
    "actual": ["actual", "done", "completed", "achieved"],
    "timeline": ["date", "timeline", "schedule", "period", "week"],
}

HEADER_CONTINUATION_TOKENS = {
    "result_level",
    "jan",
    "january",
    "feb",
    "february",
    "mar",
    "march",
    "apr",
    "april",
    "may",
    "jun",
    "june",
    "jul",
    "july",
    "aug",
    "august",
    "sep",
    "sept",
    "september",
    "oct",
    "october",
    "nov",
    "november",
    "dec",
    "december",
    "w1",
    "w2",
    "w3",
    "w4",
    "w5",
    "w6",
    "w7",
}

MONTH_HEADER_LABELS = {
    "jan": "Jan",
    "january": "Jan",
    "feb": "Feb",
    "february": "Feb",
    "mar": "Mar",
    "march": "Mar",
    "apr": "Apr",
    "april": "Apr",
    "may": "May",
    "jun": "Jun",
    "june": "Jun",
    "jul": "Jul",
    "july": "Jul",
    "aug": "Aug",
    "august": "Aug",
    "sep": "Sep",
    "sept": "Sep",
    "september": "Sep",
    "oct": "Oct",
    "october": "Oct",
    "nov": "Nov",
    "november": "Nov",
    "dec": "Dec",
    "december": "Dec",
}

POSITIVE_PROGRESS_MARKERS = {"x", "✓", "✔", "done", "yes", "y", "1"}

PREFERRED_WORKPLAN_TOKENS = {
    "summary",
    "overall",
    "workplan",
}


@dataclass
class WorkplanRecord:
    odm: str
    activity: str
    output: str
    status: str
    progress_notes: str
    planned: str
    actual: str
    timeline: str
    section: str
    source_row_number: int | None = None


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\n", " ").strip()
    return re.sub(r"\s+", " ", text)


def slugify_header(value: Any) -> str:
    text = normalize_text(value).lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def truncate_text(value: Any, max_length: int) -> str:
    return normalize_text(value)[:max_length]


def resources_dir() -> str:
    return os.path.join(app.root_path, "resources")


def is_api_request() -> bool:
    return request.path.startswith("/api/")


@app.errorhandler(HTTPException)
def handle_http_exception(error: HTTPException):
    if not is_api_request():
        return error

    message = error.description if isinstance(error.description, str) else error.name
    return jsonify({"error": message, "status": error.code}), error.code


@app.errorhandler(Exception)
def handle_unexpected_exception(error: Exception):
    if not is_api_request():
        raise error

    app.logger.exception("Unhandled API exception on %s", request.path)
    return jsonify({"error": "An unexpected server error occurred.", "status": 500}), 500


def env_flag(name: str, default: bool = False) -> bool:
    value = normalize_text(os.getenv(name, ""))
    if not value:
        return default
    return value.lower() in {"1", "true", "yes", "on"}


def database_settings() -> dict[str, Any]:
    return {
        "host": normalize_text(os.getenv("DB_HOST", "127.0.0.1")) or "127.0.0.1",
        "port": int(normalize_text(os.getenv("DB_PORT", "3306")) or "3306"),
        "user": normalize_text(os.getenv("DB_USER", "")),
        "password": os.getenv("DB_PASSWORD", ""),
        "database": normalize_text(os.getenv("DB_NAME", "")),
        "charset": "utf8mb4",
    }


def database_driver_available() -> bool:
    return pymysql is not None and DictCursor is not None


def database_configured() -> bool:
    settings = database_settings()
    return all([settings["host"], settings["user"], settings["database"]]) and settings["password"] != ""


def get_db_connection():
    if not database_driver_available():
        raise RuntimeError("PyMySQL is not installed. Add it to the environment before enabling database mode.")
    if not database_configured():
        raise RuntimeError("Database environment variables are incomplete. Check the .env configuration.")

    settings = database_settings()
    return pymysql.connect(
        host=settings["host"],
        port=settings["port"],
        user=settings["user"],
        password=settings["password"],
        database=settings["database"],
        charset=settings["charset"],
        autocommit=False,
        cursorclass=DictCursor,
    )


def use_database_backend() -> bool:
    if DEFAULT_DATA_BACKEND != "database":
        return False
    return ensure_database_ready(seed_if_empty=True)


def slugify_value(value: Any) -> str:
    return slugify_header(value).replace("_", "-")


def build_record_source_payload(record: WorkplanRecord, source_file: str, sheet_name: str) -> dict[str, Any]:
    return {
        "source_file": source_file,
        "sheet_name": sheet_name,
        "source_row_number": record.source_row_number,
        "odm": record.odm,
        "output": record.output,
        "section": record.section,
        "activity": record.activity,
        "status": record.status,
        "progress_notes": record.progress_notes,
        "planned": record.planned,
        "actual": record.actual,
        "timeline": record.timeline,
    }


def compute_record_sha(batch_id: int, sheet_option_id: int, record: WorkplanRecord) -> str:
    digest_source = "|".join(
        [
            str(batch_id),
            str(sheet_option_id),
            str(record.source_row_number or 0),
            record.odm,
            record.output,
            record.section,
            record.activity,
            record.status,
            record.progress_notes,
            record.planned,
            record.actual,
            record.timeline,
        ]
    )
    return hashlib.sha256(digest_source.encode("utf-8")).hexdigest()


def ensure_named_dimension(cursor, table: str, name_column: str, slug_column: str, value: str) -> int:
    normalized = truncate_text(value, DIMENSION_NAME_MAX_LENGTH)
    if not normalized:
        raise ValueError(f"Cannot upsert an empty value into {table}.{name_column}")

    cursor.execute(
        f"""
        INSERT INTO {table} ({name_column}, {slug_column})
        VALUES (%s, %s)
        ON DUPLICATE KEY UPDATE
            {slug_column} = VALUES({slug_column}),
            updated_at = CURRENT_TIMESTAMP
        """,
        (normalized, truncate_text(slugify_value(normalized), DIMENSION_SLUG_MAX_LENGTH)),
    )
    cursor.execute(f"SELECT id FROM {table} WHERE {name_column} = %s", (normalized,))
    row = cursor.fetchone()
    return int(row["id"])


def ensure_status_dimension(cursor, status_name: str) -> int:
    normalized = truncate_text(status_name, STATUS_NAME_MAX_LENGTH) or "Planned"
    bucket = status_bucket(normalized)
    cursor.execute(
        """
        INSERT INTO dim_status (status_name, status_bucket)
        VALUES (%s, %s)
        ON DUPLICATE KEY UPDATE
            status_bucket = VALUES(status_bucket),
            updated_at = CURRENT_TIMESTAMP
        """,
        (normalized, bucket),
    )
    cursor.execute("SELECT id FROM dim_status WHERE status_name = %s", (normalized,))
    row = cursor.fetchone()
    return int(row["id"])


def stage_selected_sheet_rows(cursor, batch_id: int, sheet_option_id: int, workbook_bytes: bytes, sheet_name: str) -> None:
    workbook = load_workbook(io.BytesIO(workbook_bytes), data_only=True, read_only=True)
    worksheet = workbook[sheet_name]
    for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
        normalized_row = [normalize_text(value) for value in row]
        if not any(normalized_row):
            continue

        cursor.execute(
            """
            INSERT INTO stg_workbook_row (
                import_batch_id,
                workbook_sheet_option_id,
                source_row_number,
                raw_row_json,
                raw_row_sha256
            ) VALUES (%s, %s, %s, %s, %s)
            """,
            (
                batch_id,
                sheet_option_id,
                row_number,
                json.dumps(list(row), ensure_ascii=False),
                hashlib.sha256(json.dumps(normalized_row, ensure_ascii=False).encode("utf-8")).hexdigest(),
            ),
        )


def ingest_workbook_bytes_to_database(
    workbook_bytes: bytes,
    source_filename: str,
    preferred_sheet_name: str,
    section_order: list[str] | None = None,
) -> dict[str, Any] | None:
    if not (database_driver_available() and database_configured()):
        return None

    workbook = load_workbook(io.BytesIO(workbook_bytes), data_only=True, read_only=True)
    preferred_sheet = normalize_text(preferred_sheet_name) or DEFAULT_WORKSHEET_PREFERENCE
    selected_sheet = resolve_sheet_name(workbook, preferred_sheet)
    sheet_options = build_sheet_options(workbook, preferred_sheet, selected_sheet)
    active_sheet_name, _, records = workbook_to_records(io.BytesIO(workbook_bytes), preferred_sheet)
    sections = section_order or DEFAULT_SECTION_ORDER
    source_hash = hashlib.sha256(workbook_bytes).hexdigest()

    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO import_batch (
                    source_filename,
                    source_file_sha256,
                    preferred_sheet_name,
                    selected_sheet_name,
                    template_sections_json,
                    etl_version,
                    records_detected,
                    etl_status,
                    started_at,
                    completed_at
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, 'loaded', CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
                """,
                (
                    normalize_text(source_filename) or "uploaded-workbook.xlsx",
                    source_hash,
                    preferred_sheet,
                    active_sheet_name,
                    json.dumps(sections, ensure_ascii=False),
                    "live-db-v1",
                    len(records),
                ),
            )
            batch_id = int(cursor.lastrowid)

            sheet_option_ids: dict[str, int] = {}
            for option in sheet_options:
                cursor.execute(
                    """
                    INSERT INTO workbook_sheet_option (
                        import_batch_id,
                        sheet_name,
                        display_name,
                        sheet_position,
                        is_selected,
                        is_recommended,
                        source_sheet_snapshot_json
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """,
                    (
                        batch_id,
                        option["name"],
                        option["displayName"],
                        option["position"],
                        int(bool(option["selected"])),
                        int(bool(option["recommended"])),
                        json.dumps(option, ensure_ascii=False),
                    ),
                )
                sheet_option_ids[option["name"]] = int(cursor.lastrowid)

            selected_sheet_option_id = sheet_option_ids[active_sheet_name]
            stage_selected_sheet_rows(cursor, batch_id, selected_sheet_option_id, workbook_bytes, active_sheet_name)

            for record in records:
                odm_id = ensure_named_dimension(cursor, "dim_odm", "odm_name", "odm_slug", record.odm or "Unassigned ODM")
                output_id = ensure_named_dimension(cursor, "dim_output", "output_name", "output_slug", record.output or record.section or "General Activities")
                section_id = ensure_named_dimension(cursor, "dim_section", "section_name", "section_slug", record.section or "General Activities")
                status_id = ensure_status_dimension(cursor, record.status)
                payload = build_record_source_payload(record, source_filename, active_sheet_name)

                cursor.execute(
                    """
                    INSERT INTO fact_workplan_record (
                        import_batch_id,
                        workbook_sheet_option_id,
                        source_row_number,
                        odm_id,
                        output_id,
                        section_id,
                        status_id,
                        activity_text,
                        progress_notes_text,
                        planned_text,
                        actual_text,
                        timeline_text,
                        source_payload_json,
                        record_sha256
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    ON DUPLICATE KEY UPDATE
                        odm_id = VALUES(odm_id),
                        output_id = VALUES(output_id),
                        section_id = VALUES(section_id),
                        status_id = VALUES(status_id),
                        activity_text = VALUES(activity_text),
                        progress_notes_text = VALUES(progress_notes_text),
                        planned_text = VALUES(planned_text),
                        actual_text = VALUES(actual_text),
                        timeline_text = VALUES(timeline_text),
                        source_payload_json = VALUES(source_payload_json),
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (
                        batch_id,
                        selected_sheet_option_id,
                        record.source_row_number,
                        odm_id,
                        output_id,
                        section_id,
                        status_id,
                        record.activity,
                        record.progress_notes,
                        record.planned,
                        record.actual,
                        record.timeline,
                        json.dumps(payload, ensure_ascii=False),
                        compute_record_sha(batch_id, selected_sheet_option_id, record),
                    ),
                )

        connection.commit()

    return {
        "batchId": batch_id,
        "sourceFile": normalize_text(source_filename) or "uploaded-workbook.xlsx",
        "selectedSheet": active_sheet_name,
        "recordsImported": len(records),
    }


def seed_database_from_resources() -> dict[str, Any]:
    template_pdf_path = os.path.join(resources_dir(), "Monthly-Progress-Report.pdf")
    section_order = DEFAULT_SECTION_ORDER
    if os.path.exists(template_pdf_path):
        with open(template_pdf_path, "rb") as template_file:
            section_order = parse_template_sections(template_file)

    imports: list[dict[str, Any]] = []
    for file_name, file_path in get_master_plan_file_map().items():
        with open(file_path, "rb") as workbook_file:
            result = ingest_workbook_bytes_to_database(
                workbook_file.read(),
                file_name,
                DEFAULT_WORKSHEET_PREFERENCE,
                section_order,
            )
            if result:
                imports.append(result)

    return {"imports": imports, "count": len(imports)}


def count_fact_records() -> int:
    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            cursor.execute("SELECT COUNT(*) AS total FROM fact_workplan_record")
            row = cursor.fetchone() or {"total": 0}
            return int(row["total"] or 0)


def ensure_database_ready(seed_if_empty: bool = True) -> bool:
    if not (database_driver_available() and database_configured()):
        return False

    try:
        total_records = count_fact_records()
        if total_records == 0 and seed_if_empty:
            seed_database_from_resources()
        return True
    except DATABASE_BACKEND_EXCEPTIONS as exc:  # pragma: no cover - defensive runtime fallback
        app.logger.warning("Database backend unavailable, falling back to workbook mode: %s", exc)
        return False


def database_master_plan_payload(
    file_name: str,
    sheet_name: str,
    role: str,
    page: int,
    page_size: int,
    search_term: str,
) -> dict[str, Any]:
    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT ib.id, ib.source_filename, ib.selected_sheet_name, ib.created_at
                FROM import_batch ib
                INNER JOIN (
                    SELECT source_filename, MAX(id) AS latest_id
                    FROM import_batch
                    GROUP BY source_filename
                ) latest ON latest.latest_id = ib.id
                ORDER BY ib.source_filename ASC
                """
            )
            file_rows = cursor.fetchall() or []
            if not file_rows:
                return {
                    "files": [],
                    "selectedFile": "",
                    "availableSheets": [],
                    "selectedSheet": "",
                    "headers": DB_MASTER_PLAN_HEADERS,
                    "records": [],
                    "summary": {"totalRecords": 0, "filteredRecords": 0, "headerRow": 0, "sheetCount": 0, "columnCount": len(DB_MASTER_PLAN_HEADERS)},
                    "pagination": {"page": 1, "pageSize": page_size, "totalPages": 1, "hasPrevious": False, "hasNext": False},
                    "search": search_term,
                    "permissions": get_master_plan_permissions(role, "", ""),
                }

            selected_file = normalize_text(file_name) or file_rows[0]["source_filename"]
            selected_batch = next((row for row in file_rows if row["source_filename"] == selected_file), file_rows[0])
            selected_file = selected_batch["source_filename"]

            cursor.execute(
                """
                SELECT id, sheet_name, display_name, sheet_position, is_selected, is_recommended
                FROM workbook_sheet_option
                WHERE import_batch_id = %s
                ORDER BY sheet_position ASC, id ASC
                """,
                (selected_batch["id"],),
            )
            sheet_rows = cursor.fetchall() or []
            active_sheet = normalize_text(sheet_name) or normalize_text(selected_batch.get("selected_sheet_name", ""))
            if sheet_rows:
                active_sheet = next((row["sheet_name"] for row in sheet_rows if row["sheet_name"] == active_sheet), sheet_rows[0]["sheet_name"])
            selected_sheet_row = next((row for row in sheet_rows if row["sheet_name"] == active_sheet), sheet_rows[0] if sheet_rows else None)

            file_options = [
                {"name": row["source_filename"], "displayName": row["source_filename"], "selected": row["source_filename"] == selected_file}
                for row in file_rows
            ]
            sheet_options = [
                {
                    "name": row["sheet_name"],
                    "displayName": row.get("display_name") or row["sheet_name"],
                    "selected": row["sheet_name"] == active_sheet,
                    "recommended": bool(row["is_recommended"]),
                }
                for row in sheet_rows
            ]

            search_sql = ""
            params: list[Any] = [selected_batch["id"], selected_sheet_row["id"] if selected_sheet_row else 0]
            if search_term:
                search_sql = """
                    AND (
                        ib.source_filename LIKE %s OR
                        wso.sheet_name LIKE %s OR
                        d_odm.odm_name LIKE %s OR
                        d_output.output_name LIKE %s OR
                        d_section.section_name LIKE %s OR
                        ds.status_name LIKE %s OR
                        f.activity_text LIKE %s OR
                        f.progress_notes_text LIKE %s OR
                        f.planned_text LIKE %s OR
                        f.actual_text LIKE %s OR
                        f.timeline_text LIKE %s
                    )
                """
                like_term = f"%{search_term}%"
                params.extend([like_term] * 11)

            count_sql = f"""
                SELECT COUNT(*) AS total
                FROM fact_workplan_record f
                JOIN import_batch ib ON ib.id = f.import_batch_id
                JOIN workbook_sheet_option wso ON wso.id = f.workbook_sheet_option_id
                JOIN dim_odm d_odm ON d_odm.id = f.odm_id
                JOIN dim_output d_output ON d_output.id = f.output_id
                JOIN dim_section d_section ON d_section.id = f.section_id
                JOIN dim_status ds ON ds.id = f.status_id
                WHERE f.import_batch_id = %s AND f.workbook_sheet_option_id = %s
                {search_sql}
            """
            cursor.execute(count_sql, tuple(params))
            filtered_total = int((cursor.fetchone() or {}).get("total") or 0)

            cursor.execute(
                "SELECT COUNT(*) AS total FROM fact_workplan_record WHERE import_batch_id = %s AND workbook_sheet_option_id = %s",
                (selected_batch["id"], selected_sheet_row["id"] if selected_sheet_row else 0),
            )
            total_records = int((cursor.fetchone() or {}).get("total") or 0)

            total_pages = max(1, (filtered_total + page_size - 1) // page_size) if filtered_total else 1
            safe_page = min(max(page, 1), total_pages)
            offset = (safe_page - 1) * page_size

            data_sql = f"""
                SELECT
                    f.id,
                    f.source_row_number,
                    ib.source_filename,
                    wso.sheet_name,
                    d_odm.odm_name,
                    d_output.output_name,
                    d_section.section_name,
                    ds.status_name,
                    f.activity_text,
                    f.progress_notes_text,
                    f.planned_text,
                    f.actual_text,
                    f.timeline_text
                FROM fact_workplan_record f
                JOIN import_batch ib ON ib.id = f.import_batch_id
                JOIN workbook_sheet_option wso ON wso.id = f.workbook_sheet_option_id
                JOIN dim_odm d_odm ON d_odm.id = f.odm_id
                JOIN dim_output d_output ON d_output.id = f.output_id
                JOIN dim_section d_section ON d_section.id = f.section_id
                JOIN dim_status ds ON ds.id = f.status_id
                WHERE f.import_batch_id = %s AND f.workbook_sheet_option_id = %s
                {search_sql}
                ORDER BY COALESCE(f.source_row_number, f.id), f.id
                LIMIT %s OFFSET %s
            """
            data_params = params + [page_size, offset]
            cursor.execute(data_sql, tuple(data_params))
            rows = cursor.fetchall() or []

            records = []
            for row in rows:
                values = {
                    "source_file": row["source_filename"],
                    "sheet_name": row["sheet_name"],
                    "odm": row["odm_name"],
                    "output": row["output_name"],
                    "section": row["section_name"],
                    "activity": row["activity_text"],
                    "status": row["status_name"],
                    "progress_notes": row["progress_notes_text"],
                    "planned": row["planned_text"],
                    "actual": row["actual_text"],
                    "timeline": row["timeline_text"],
                }
                preview = " - ".join(part for part in [row["odm_name"], row["activity_text"]] if part)
                records.append({"id": row["id"], "rowNumber": row["id"], "preview": preview, "values": values})

            permissions = get_master_plan_permissions(role, selected_file, active_sheet)
            return {
                "files": file_options,
                "selectedFile": selected_file,
                "availableSheets": sheet_options,
                "selectedSheet": active_sheet,
                "headers": DB_MASTER_PLAN_HEADERS,
                "records": records,
                "summary": {
                    "totalRecords": total_records,
                    "filteredRecords": filtered_total,
                    "headerRow": 0,
                    "sheetCount": len(sheet_rows),
                    "columnCount": len(DB_MASTER_PLAN_HEADERS),
                },
                "pagination": {
                    "page": safe_page,
                    "pageSize": page_size,
                    "totalPages": total_pages,
                    "hasPrevious": safe_page > 1,
                    "hasNext": safe_page < total_pages,
                },
                "search": search_term,
                "permissions": permissions,
            }


def ensure_master_plan_reference(cursor, file_name: str, sheet_name: str) -> tuple[int, int, str, str]:
    cursor.execute(
        "SELECT id, source_filename FROM import_batch WHERE source_filename = %s ORDER BY id DESC LIMIT 1",
        (file_name,),
    )
    batch = cursor.fetchone()
    if not batch:
        cursor.execute(
            """
            INSERT INTO import_batch (
                source_filename,
                selected_sheet_name,
                template_sections_json,
                etl_version,
                records_detected,
                etl_status,
                started_at,
                completed_at
            ) VALUES (%s, %s, %s, %s, 0, 'loaded', CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)
            """,
            (file_name, sheet_name, json.dumps(DEFAULT_SECTION_ORDER), "live-db-manual-v1"),
        )
        batch_id = int(cursor.lastrowid)
        selected_file = file_name
    else:
        batch_id = int(batch["id"])
        selected_file = batch["source_filename"]

    cursor.execute(
        "SELECT id, sheet_name FROM workbook_sheet_option WHERE import_batch_id = %s AND sheet_name = %s LIMIT 1",
        (batch_id, sheet_name),
    )
    sheet = cursor.fetchone()
    if not sheet:
        cursor.execute(
            """
            INSERT INTO workbook_sheet_option (
                import_batch_id,
                sheet_name,
                display_name,
                sheet_position,
                is_selected,
                is_recommended,
                source_sheet_snapshot_json
            ) VALUES (%s, %s, %s, 0, 1, 1, %s)
            """,
            (batch_id, sheet_name, sheet_name, json.dumps({"name": sheet_name, "displayName": sheet_name, "selected": True, "recommended": True})),
        )
        sheet_id = int(cursor.lastrowid)
        selected_sheet = sheet_name
    else:
        sheet_id = int(sheet["id"])
        selected_sheet = sheet["sheet_name"]

    return batch_id, sheet_id, selected_file, selected_sheet


def create_database_master_plan_record(file_name: str, sheet_name: str, values: dict[str, Any]) -> dict[str, Any]:
    source_file = normalize_text(file_name) or "Manual Entry"
    selected_sheet = normalize_text(sheet_name) or DEFAULT_WORKSHEET_PREFERENCE
    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            batch_id, sheet_option_id, resolved_file, resolved_sheet = ensure_master_plan_reference(cursor, source_file, selected_sheet)
            odm_id = ensure_named_dimension(cursor, "dim_odm", "odm_name", "odm_slug", values.get("odm", "Unassigned ODM"))
            output_id = ensure_named_dimension(cursor, "dim_output", "output_name", "output_slug", values.get("output", values.get("section", "General Activities")))
            section_id = ensure_named_dimension(cursor, "dim_section", "section_name", "section_slug", values.get("section", "General Activities"))
            status_id = ensure_status_dimension(cursor, values.get("status", "Planned"))

            manual_record = WorkplanRecord(
                odm=normalize_text(values.get("odm", "Unassigned ODM")) or "Unassigned ODM",
                output=normalize_text(values.get("output", values.get("section", "General Activities"))) or "General Activities",
                activity=normalize_text(values.get("activity", "")) or "Unnamed Activity",
                status=normalize_text(values.get("status", "Planned")) or "Planned",
                progress_notes=normalize_text(values.get("progress_notes", "")),
                planned=normalize_text(values.get("planned", "")),
                actual=normalize_text(values.get("actual", "")),
                timeline=normalize_text(values.get("timeline", "")),
                section=normalize_text(values.get("section", "General Activities")) or "General Activities",
                source_row_number=None,
            )

            cursor.execute(
                """
                INSERT INTO fact_workplan_record (
                    import_batch_id,
                    workbook_sheet_option_id,
                    source_row_number,
                    odm_id,
                    output_id,
                    section_id,
                    status_id,
                    activity_text,
                    progress_notes_text,
                    planned_text,
                    actual_text,
                    timeline_text,
                    source_payload_json,
                    record_sha256
                ) VALUES (%s, %s, NULL, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    batch_id,
                    sheet_option_id,
                    odm_id,
                    output_id,
                    section_id,
                    status_id,
                    manual_record.activity,
                    manual_record.progress_notes,
                    manual_record.planned,
                    manual_record.actual,
                    manual_record.timeline,
                    json.dumps(build_record_source_payload(manual_record, resolved_file, resolved_sheet), ensure_ascii=False),
                    compute_record_sha(batch_id, sheet_option_id, manual_record),
                ),
            )
            record_id = int(cursor.lastrowid)
        connection.commit()

    return {"id": record_id, "selectedFile": resolved_file, "selectedSheet": resolved_sheet}


def update_database_master_plan_record(record_id: int, values: dict[str, Any]) -> None:
    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            cursor.execute(
                "SELECT import_batch_id, workbook_sheet_option_id FROM fact_workplan_record WHERE id = %s LIMIT 1",
                (record_id,),
            )
            existing = cursor.fetchone()
            if not existing:
                raise FileNotFoundError("Database workplan record not found.")

            odm_id = ensure_named_dimension(cursor, "dim_odm", "odm_name", "odm_slug", values.get("odm", "Unassigned ODM"))
            output_id = ensure_named_dimension(cursor, "dim_output", "output_name", "output_slug", values.get("output", values.get("section", "General Activities")))
            section_id = ensure_named_dimension(cursor, "dim_section", "section_name", "section_slug", values.get("section", "General Activities"))
            status_id = ensure_status_dimension(cursor, values.get("status", "Planned"))

            cursor.execute(
                """
                UPDATE fact_workplan_record
                SET odm_id = %s,
                    output_id = %s,
                    section_id = %s,
                    status_id = %s,
                    activity_text = %s,
                    progress_notes_text = %s,
                    planned_text = %s,
                    actual_text = %s,
                    timeline_text = %s,
                    source_payload_json = %s,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = %s
                """,
                (
                    odm_id,
                    output_id,
                    section_id,
                    status_id,
                    normalize_text(values.get("activity", "")) or "Unnamed Activity",
                    normalize_text(values.get("progress_notes", "")),
                    normalize_text(values.get("planned", "")),
                    normalize_text(values.get("actual", "")),
                    normalize_text(values.get("timeline", "")),
                    json.dumps(values, ensure_ascii=False),
                    record_id,
                ),
            )
        connection.commit()


def delete_database_master_plan_record(record_id: int) -> bool:
    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            cursor.execute("DELETE FROM fact_workplan_record WHERE id = %s", (record_id,))
            deleted = cursor.rowcount > 0
        connection.commit()
    return deleted


def fetch_dashboard_overview() -> dict[str, Any]:
    with closing(get_db_connection()) as connection:
        with connection.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    COUNT(*) AS total_activities,
                    SUM(CASE WHEN ds.status_bucket = 'completed' THEN 1 ELSE 0 END) AS completed,
                    SUM(CASE WHEN ds.status_bucket = 'in_progress' THEN 1 ELSE 0 END) AS in_progress,
                    SUM(CASE WHEN ds.status_bucket = 'at_risk' THEN 1 ELSE 0 END) AS at_risk
                FROM fact_workplan_record f
                JOIN dim_status ds ON ds.id = f.status_id
                """
            )
            totals = cursor.fetchone() or {}

            cursor.execute(
                """
                SELECT
                    ib.source_filename AS label,
                    COUNT(*) AS total
                FROM fact_workplan_record f
                JOIN import_batch ib ON ib.id = f.import_batch_id
                GROUP BY ib.id, ib.source_filename
                ORDER BY ib.id DESC
                LIMIT 6
                """
            )
            trend_rows = list(reversed(cursor.fetchall() or []))

            cursor.execute(
                """
                SELECT
                    d_output.output_name AS label,
                    SUM(CASE WHEN ds.status_bucket = 'completed' THEN 1 ELSE 0 END) AS completed,
                    SUM(CASE WHEN ds.status_bucket = 'in_progress' THEN 1 ELSE 0 END) AS in_progress,
                    SUM(CASE WHEN ds.status_bucket = 'at_risk' THEN 1 ELSE 0 END) AS at_risk
                FROM fact_workplan_record f
                JOIN dim_output d_output ON d_output.id = f.output_id
                JOIN dim_status ds ON ds.id = f.status_id
                GROUP BY d_output.id, d_output.output_name
                ORDER BY COUNT(*) DESC, d_output.output_name ASC
                LIMIT 5
                """
            )
            output_rows = cursor.fetchall() or []

            cursor.execute(
                """
                SELECT
                    d_output.output_name AS output,
                    f.activity_text AS activity,
                    ds.status_name AS status,
                    COALESCE(NULLIF(f.timeline_text, ''), 'Schedule not specified') AS timeline
                FROM fact_workplan_record f
                JOIN dim_output d_output ON d_output.id = f.output_id
                JOIN dim_status ds ON ds.id = f.status_id
                ORDER BY f.updated_at DESC, f.id DESC
                LIMIT 5
                """
            )
            recent_rows = cursor.fetchall() or []

            cursor.execute(
                """
                SELECT
                    ds.status_bucket,
                    f.activity_text AS activity,
                    COALESCE(NULLIF(f.timeline_text, ''), 'Review and assign the next delivery window') AS timeline,
                    COALESCE(NULLIF(f.progress_notes_text, ''), NULLIF(f.actual_text, ''), 'Update this activity with a concise implementation note.') AS notes
                FROM fact_workplan_record f
                JOIN dim_status ds ON ds.id = f.status_id
                WHERE ds.status_bucket IN ('at_risk', 'in_progress', 'planned')
                ORDER BY FIELD(ds.status_bucket, 'at_risk', 'in_progress', 'planned'), f.updated_at DESC, f.id DESC
                LIMIT 4
                """
            )
            next_step_rows = cursor.fetchall() or []

            cursor.execute(
                """
                SELECT
                    COUNT(*) AS import_batches,
                    SUM(CASE WHEN etl_status = 'loaded' THEN 1 ELSE 0 END) AS loaded_batches,
                    MAX(completed_at) AS last_completed_at
                FROM import_batch
                """
            )
            import_summary = cursor.fetchone() or {}

            cursor.execute("SELECT COUNT(*) AS worksheets FROM workbook_sheet_option")
            worksheet_summary = cursor.fetchone() or {}

    total_activities = int(totals.get("total_activities") or 0)
    completed = int(totals.get("completed") or 0)
    in_progress = int(totals.get("in_progress") or 0)
    at_risk = int(totals.get("at_risk") or 0)
    planned = max(total_activities - completed - in_progress - at_risk, 0)

    total_imports = int(import_summary.get("import_batches") or 0)
    loaded_batches = int(import_summary.get("loaded_batches") or 0)
    total_worksheets = int(worksheet_summary.get("worksheets") or 0)
    freshness = normalize_text(import_summary.get("last_completed_at", "")) or "Not imported yet"

    total_chart_base = max(total_activities, 1)
    output_distribution = []
    for row in output_rows:
        row_total = int(row.get("completed") or 0) + int(row.get("in_progress") or 0) + int(row.get("at_risk") or 0)
        output_distribution.append(
            {
                "label": row["label"],
                "percentage": round((row_total / total_chart_base) * 100),
            }
        )

    next_steps = []
    for item in next_step_rows:
        bucket = item["status_bucket"]
        priority = "Immediate" if bucket == "at_risk" else "This Week" if bucket == "in_progress" else "Planned"
        next_steps.append(
            {
                "priority": priority,
                "title": item["activity"],
                "description": f"{item['notes']} Timeline: {item['timeline']}.",
            }
        )

    return {
        "summary": {
            "totalActivities": total_activities,
            "completed": completed,
            "inProgress": in_progress,
            "atRisk": at_risk,
            "planned": planned,
        },
        "trend": [{"label": row["label"], "value": int(row.get("total") or 0)} for row in trend_rows],
        "outputMix": [
            {
                "label": row["label"],
                "completed": int(row.get("completed") or 0),
                "inProgress": int(row.get("in_progress") or 0),
                "atRisk": int(row.get("at_risk") or 0),
            }
            for row in output_rows
        ],
        "recentActivities": recent_rows,
        "nextSteps": next_steps,
        "dataOps": {
            "imports": total_imports,
            "worksheets": total_worksheets,
            "loadedBatches": loaded_batches,
            "records": total_activities,
            "freshness": freshness,
            "distribution": output_distribution,
        },
    }


def _read_json_file(path: str) -> dict[str, Any] | None:
    try:
        with open(path, "r", encoding="utf-8") as handle:
            payload = json.load(handle)
            return payload if isinstance(payload, dict) else None
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return None


def _normalize_role_policy_entry(raw: dict[str, Any] | None, fallback: dict[str, Any], role_name: str) -> dict[str, Any]:
    source = raw if isinstance(raw, dict) else {}
    normalized = {
        flag: bool(source[flag]) if flag in source else bool(fallback.get(flag, False))
        for flag in MASTER_PLAN_POLICY_FLAGS
    }

    label = normalize_text(source.get("label", ""))
    if label:
        normalized["label"] = label
    else:
        fallback_label = normalize_text(fallback.get("label", ""))
        normalized["label"] = fallback_label or role_name.title()

    return normalized


def _normalize_file_sheet_rule(rule: dict[str, Any]) -> dict[str, Any] | None:
    if not isinstance(rule, dict):
        return None

    file_name = normalize_text(rule.get("file", "*")) or "*"
    sheet_name = normalize_text(rule.get("sheet", "*")) or "*"
    roles = rule.get("roles")
    if not isinstance(roles, dict) or not roles:
        return None

    normalized_roles: dict[str, dict[str, Any]] = {}
    for role_name, role_policy in roles.items():
        role_key = normalize_text(role_name).lower()
        if not role_key:
            continue
        if not isinstance(role_policy, dict):
            continue

        scoped: dict[str, Any] = {}
        for flag in MASTER_PLAN_POLICY_FLAGS:
            if flag in role_policy:
                scoped[flag] = bool(role_policy[flag])

        if "label" in role_policy:
            label = normalize_text(role_policy.get("label", ""))
            if label:
                scoped["label"] = label

        if scoped:
            normalized_roles[role_key] = scoped

    if not normalized_roles:
        return None

    return {
        "file": file_name,
        "sheet": sheet_name,
        "roles": normalized_roles,
    }


def _merge_master_plan_role_policy(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    merged = deepcopy(base)

    override_roles = override.get("roles")
    if isinstance(override_roles, dict):
        for role_name, role_policy in override_roles.items():
            role_key = normalize_text(role_name).lower()
            if not role_key:
                continue
            fallback = merged["roles"].get(role_key, merged["roles"].get("viewer", {}))
            merged["roles"][role_key] = _normalize_role_policy_entry(role_policy, fallback, role_key)

    if "fileSheetPolicies" in override and isinstance(override.get("fileSheetPolicies"), list):
        normalized_rules = [
            normalized
            for rule in override["fileSheetPolicies"]
            if (normalized := _normalize_file_sheet_rule(rule)) is not None
        ]
        merged["fileSheetPolicies"] = normalized_rules

    return merged


def get_master_plan_role_policy() -> dict[str, Any]:
    cached_policy = app.config.get("_MASTER_PLAN_ROLE_POLICY_CACHE")
    if isinstance(cached_policy, dict):
        return cached_policy

    policy = deepcopy(DEFAULT_MASTER_PLAN_ROLE_POLICY)

    default_policy_path = os.path.join(resources_dir(), "master_plan_role_policy.json")
    policy_path = normalize_text(os.getenv(MASTER_PLAN_ROLE_POLICY_FILE_ENV, default_policy_path))
    file_payload = _read_json_file(policy_path)
    if file_payload:
        policy = _merge_master_plan_role_policy(policy, file_payload)

    env_policy_raw = os.getenv(MASTER_PLAN_ROLE_POLICY_JSON_ENV, "")
    env_policy_text = normalize_text(env_policy_raw)
    if env_policy_text:
        try:
            env_payload = json.loads(env_policy_text)
            if isinstance(env_payload, dict):
                policy = _merge_master_plan_role_policy(policy, env_payload)
        except json.JSONDecodeError:
            pass

    roles = policy.get("roles")
    if not isinstance(roles, dict) or not roles:
        policy["roles"] = deepcopy(DEFAULT_MASTER_PLAN_ROLE_POLICY["roles"])

    app.config["_MASTER_PLAN_ROLE_POLICY_CACHE"] = policy
    return policy


def _scope_matches(rule_value: str, target_value: str) -> bool:
    normalized_rule = normalize_text(rule_value).lower()
    normalized_target = normalize_text(target_value).lower()
    return normalized_rule in {"", "*"} or normalized_rule == normalized_target


def get_effective_master_plan_role_policy(role: str, file_name: str, sheet_name: str) -> dict[str, Any]:
    policy = get_master_plan_role_policy()
    all_roles = policy.get("roles", {})

    role_key = normalize_text(role).lower()
    base = all_roles.get(role_key) or all_roles.get("viewer") or next(iter(all_roles.values()), {
        "canCreate": False,
        "canUpdate": False,
        "canDelete": False,
        "label": "Viewer",
    })

    effective = deepcopy(base)
    rules = policy.get("fileSheetPolicies")
    if isinstance(rules, list):
        for rule in rules:
            if not isinstance(rule, dict):
                continue

            if not _scope_matches(rule.get("file", "*"), file_name):
                continue
            if not _scope_matches(rule.get("sheet", "*"), sheet_name):
                continue

            scoped_roles = rule.get("roles")
            if not isinstance(scoped_roles, dict):
                continue

            scoped = scoped_roles.get(role_key) or scoped_roles.get("*")
            if not isinstance(scoped, dict):
                continue

            for flag in MASTER_PLAN_POLICY_FLAGS:
                if flag in scoped:
                    effective[flag] = bool(scoped[flag])

            if "label" in scoped:
                label = normalize_text(scoped.get("label", ""))
                if label:
                    effective["label"] = label

    return effective


def get_master_plan_file_map() -> dict[str, str]:
    base = resources_dir()
    file_map: dict[str, str] = {}
    for file_name in MASTER_PLAN_FILES:
        path = os.path.join(base, file_name)
        if os.path.exists(path):
            file_map[file_name] = path
    return file_map


def resolve_master_plan_path(file_name: str) -> tuple[str, str]:
    file_map = get_master_plan_file_map()
    if not file_map:
        raise FileNotFoundError("No configured master plan workbooks were found in resources/.")

    requested = normalize_text(file_name)
    if requested and requested in file_map:
        return requested, file_map[requested]

    first_name = next(iter(file_map.keys()))
    return first_name, file_map[first_name]


def normalize_header_label(value: Any, fallback_index: int) -> str:
    label = normalize_text(value)
    return label if label else f"Column {fallback_index}"


def detect_master_plan_header_row(sample_rows: list[tuple[Any, ...]]) -> int:
    if not sample_rows:
        return 0

    best_idx = 0
    best_score = -1

    for idx, row in enumerate(sample_rows[:40]):
        values = [normalize_text(cell) for cell in row]
        non_empty = [value for value in values if value]
        if len(non_empty) < 2:
            continue

        row_score = len(non_empty)
        joined = " ".join(non_empty).lower()

        if any(hint in joined for hint in MASTER_PLAN_HEADER_HINTS):
            row_score += 8
        if "no." in joined and "activity" in joined:
            row_score += 12
        if "result level" in joined:
            row_score += 6
        if "pd output" in joined:
            row_score += 6

        if row_score > best_score:
            best_score = row_score
            best_idx = idx

    return best_idx


def build_master_plan_headers(ws) -> tuple[int, list[dict[str, Any]]]:
    sample_rows = list(ws.iter_rows(values_only=True, min_row=1, max_row=min(ws.max_row, 60)))
    if not sample_rows:
        return 0, []

    header_idx = detect_master_plan_header_row(sample_rows)
    header_row = sample_rows[header_idx]
    max_col = max(ws.max_column, len(header_row))

    headers: list[dict[str, Any]] = []
    seen_keys: set[str] = set()

    for col_index in range(1, max_col + 1):
        raw_label = header_row[col_index - 1] if col_index - 1 < len(header_row) else ""
        label = normalize_header_label(raw_label, col_index)
        key_base = slugify_header(label) or f"column_{col_index}"
        key = key_base
        suffix = 2
        while key in seen_keys:
            key = f"{key_base}_{suffix}"
            suffix += 1
        seen_keys.add(key)

        headers.append(
            {
                "key": key,
                "label": label,
                "columnIndex": col_index,
            }
        )

    return header_idx + 1, headers


def parse_master_plan_records(ws, header_row_number: int, headers: list[dict[str, Any]]) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []

    if not headers:
        return records

    no_key = next((h["key"] for h in headers if h["key"] in {"no", "no_"} or h["label"].lower().startswith("no")), "")
    activity_key = next((h["key"] for h in headers if "activity" in h["key"] or "task" in h["key"]), "")

    for row_number in range(header_row_number + 1, ws.max_row + 1):
        values: dict[str, str] = {}
        non_empty_count = 0

        for header in headers:
            cell_value = ws.cell(row=row_number, column=header["columnIndex"]).value
            normalized = normalize_text(cell_value)
            values[header["key"]] = normalized
            if normalized:
                non_empty_count += 1

        if non_empty_count == 0:
            continue

        no_value = values.get(no_key, "") if no_key else ""
        activity_value = values.get(activity_key, "") if activity_key else ""

        if non_empty_count == 1 and not no_value and not activity_value:
            continue

        preview_parts = [part for part in [no_value, activity_value] if part]
        preview = " - ".join(preview_parts) if preview_parts else next((v for v in values.values() if v), "Row")

        records.append(
            {
                "id": row_number,
                "rowNumber": row_number,
                "preview": preview,
                "values": values,
            }
        )

    return records


def get_master_plan_role() -> str:
    available_roles = get_master_plan_role_policy().get("roles", {})
    requested_role = normalize_text(request.headers.get("X-User-Role", "")).lower()

    if not requested_role:
        requested_role = normalize_text(request.args.get("role", "")).lower()

    if not requested_role:
        body = request.get_json(silent=True) or {}
        requested_role = normalize_text(body.get("role", "")).lower()

    if requested_role not in available_roles:
        if "editor" in available_roles:
            return "editor"
        if "viewer" in available_roles:
            return "viewer"
        return next(iter(available_roles.keys()), "editor")
    return requested_role


def get_pagination_params() -> tuple[int, int, str]:
    page_raw = normalize_text(request.args.get("page", "1"))
    page_size_raw = normalize_text(request.args.get("pageSize", str(MASTER_PLAN_DEFAULT_PAGE_SIZE)))
    search_term = normalize_text(request.args.get("search", ""))

    try:
        page = int(page_raw)
    except ValueError:
        page = 1

    try:
        page_size = int(page_size_raw)
    except ValueError:
        page_size = MASTER_PLAN_DEFAULT_PAGE_SIZE

    page = max(page, 1)
    page_size = max(1, min(page_size, MASTER_PLAN_MAX_PAGE_SIZE))
    return page, page_size, search_term


def can_delete_for_file_sheet(role: str, file_name: str, sheet_name: str) -> tuple[bool, str | None]:
    policy = get_effective_master_plan_role_policy(role, file_name, sheet_name)
    if not bool(policy.get("canDelete", False)):
        return False, f"Delete is restricted for role '{role}' on {file_name} / {sheet_name}."

    return True, None


def get_master_plan_permissions(role: str, file_name: str, sheet_name: str) -> dict[str, Any]:
    base = get_effective_master_plan_role_policy(role, file_name, sheet_name)
    can_delete, delete_reason = can_delete_for_file_sheet(role, file_name, sheet_name)

    return {
        "role": role,
        "roleLabel": base.get("label", role.title()),
        "canCreate": bool(base.get("canCreate", False)),
        "canUpdate": bool(base.get("canUpdate", False)),
        "canDelete": bool(can_delete),
        "deleteDeniedReason": delete_reason,
    }


def apply_master_plan_search(records: list[dict[str, Any]], search_term: str) -> list[dict[str, Any]]:
    if not search_term:
        return records

    needle = search_term.lower()
    filtered: list[dict[str, Any]] = []

    for record in records:
        values = record.get("values", {})
        if any(needle in normalize_text(value).lower() for value in values.values()):
            filtered.append(record)

    return filtered


def paginate_master_plan_records(records: list[dict[str, Any]], page: int, page_size: int) -> tuple[list[dict[str, Any]], int, int]:
    total = len(records)
    total_pages = max(1, (total + page_size - 1) // page_size)
    safe_page = min(max(1, page), total_pages)

    start = (safe_page - 1) * page_size
    end = start + page_size
    return records[start:end], safe_page, total_pages


def master_plan_payload(
    file_name: str,
    sheet_name: str,
    role: str,
    page: int,
    page_size: int,
    search_term: str,
) -> dict[str, Any]:
    selected_file_name, file_path = resolve_master_plan_path(file_name)
    workbook = load_workbook(file_path, data_only=True)
    active_sheet_name = resolve_sheet_name(workbook, sheet_name)
    worksheet = workbook[active_sheet_name]

    header_row_number, headers = build_master_plan_headers(worksheet)
    all_records = parse_master_plan_records(worksheet, header_row_number, headers)
    filtered_records = apply_master_plan_search(all_records, search_term)
    paged_records, safe_page, total_pages = paginate_master_plan_records(filtered_records, page, page_size)

    summary = {
        "totalRecords": len(all_records),
        "filteredRecords": len(filtered_records),
        "headerRow": header_row_number,
        "sheetCount": len(workbook.sheetnames),
        "columnCount": len(headers),
    }

    file_map = get_master_plan_file_map()
    file_options = [
        {
            "name": name,
            "displayName": name,
            "selected": name == selected_file_name,
        }
        for name in file_map.keys()
    ]

    sheet_options = [
        {
            "name": name,
            "displayName": name,
            "selected": name == active_sheet_name,
        }
        for name in workbook.sheetnames
    ]

    permissions = get_master_plan_permissions(role, selected_file_name, active_sheet_name)

    return {
        "files": file_options,
        "selectedFile": selected_file_name,
        "availableSheets": sheet_options,
        "selectedSheet": active_sheet_name,
        "headers": headers,
        "records": paged_records,
        "summary": summary,
        "pagination": {
            "page": safe_page,
            "pageSize": page_size,
            "totalPages": total_pages,
            "hasPrevious": safe_page > 1,
            "hasNext": safe_page < total_pages,
        },
        "search": search_term,
        "permissions": permissions,
    }


def tokenize_slug(value: Any) -> set[str]:
    return {token for token in slugify_header(value).split("_") if token}


def score_header(header: str, aliases: Iterable[str]) -> int:
    score = 0
    for alias in aliases:
        alias_slug = slugify_header(alias)
        if header == alias_slug:
            score += 10
        elif alias_slug in header:
            score += 5
    return score


def find_header_row(rows: list[tuple[Any, ...]]) -> tuple[int, list[str]]:
    best_index = 0
    best_headers: list[str] = []
    best_score = -1

    for idx, row in enumerate(rows[:25]):
        headers = [slugify_header(cell) for cell in row]
        populated = [header for header in headers if header]
        if len(populated) < 2:
            continue

        row_score = 0
        for aliases in HEADER_PATTERNS.values():
            row_score += max((score_header(header, aliases) for header in populated), default=0)

        if row_score > best_score:
            best_score = row_score
            best_index = idx
            best_headers = headers

    if not best_headers:
        fallback = [f"column_{i + 1}" for i in range(len(rows[0]) if rows else 0)]
        return 0, fallback

    return best_index, [header or f"column_{i + 1}" for i, header in enumerate(best_headers)]


def build_headers(rows: list[tuple[Any, ...]], header_row_index: int) -> tuple[int, list[str]]:
    header_rows = [rows[header_row_index]]
    next_row_index = header_row_index + 1

    while next_row_index < min(len(rows), header_row_index + 4):
        candidate_row = [normalize_text(cell) for cell in rows[next_row_index]]
        if not is_header_continuation_row(candidate_row):
            break
        header_rows.append(rows[next_row_index])
        next_row_index += 1

    column_count = max((len(row) for row in header_rows), default=0)
    merged_headers: list[str] = []

    for column_index in range(column_count):
        parts: list[str] = []
        for row in header_rows:
            if column_index >= len(row):
                continue

            slug = slugify_header(row[column_index])
            if slug and slug not in parts:
                parts.append(slug)

        merged_headers.append("_".join(parts) or f"column_{column_index + 1}")

    return next_row_index, merged_headers


def resolve_sheet_name(workbook, preferred_name: str) -> str:
    if preferred_name and preferred_name in workbook.sheetnames:
        return preferred_name

    preferred_slug = slugify_header(preferred_name)
    for sheet_name in workbook.sheetnames:
        if slugify_header(sheet_name) == preferred_slug:
            return sheet_name

    for sheet_name in workbook.sheetnames:
        if preferred_slug and preferred_slug in slugify_header(sheet_name):
            return sheet_name

    preferred_tokens = tokenize_slug(preferred_name)
    ranked_sheets: list[tuple[int, str]] = []
    for sheet_position, sheet_name in enumerate(workbook.sheetnames):
        sheet_tokens = tokenize_slug(sheet_name)
        overlap = len(preferred_tokens & sheet_tokens)

        score = overlap * 5
        if {"overall", "workplan"}.issubset(sheet_tokens):
            score += 8
        if "summary" in sheet_tokens:
            score += 4
        if "activity" in sheet_tokens:
            score += 2
        if {"acronym", "key"} & sheet_tokens:
            score -= 8
        if "draft" in sheet_tokens:
            score -= 3
        if "form" in sheet_tokens:
            score -= 2

        ranked_sheets.append((score - sheet_position, sheet_name))

    best_score, best_sheet = max(ranked_sheets, default=(0, workbook.sheetnames[0]))
    if best_score > 0:
        return best_sheet

    return workbook.sheetnames[0]


def score_sheet_recommendation(sheet_name: str, preferred_name: str) -> int:
    preferred_slug = slugify_header(preferred_name)
    preferred_tokens = tokenize_slug(preferred_name)
    sheet_tokens = tokenize_slug(sheet_name)

    score = len(preferred_tokens & sheet_tokens) * 5
    if slugify_header(sheet_name) == preferred_slug:
        score += 10
    if PREFERRED_WORKPLAN_TOKENS.issubset(sheet_tokens):
        score += 8
    if "summary" in sheet_tokens:
        score += 4
    if "activity" in sheet_tokens:
        score += 2
    if {"acronym", "key"} & sheet_tokens:
        score -= 8
    if "draft" in sheet_tokens:
        score -= 3
    if "form" in sheet_tokens:
        score -= 2

    return score


def build_sheet_options(workbook, preferred_name: str, selected_sheet: str) -> list[dict[str, Any]]:
    ranked_scores = {
        sheet_name: score_sheet_recommendation(sheet_name, preferred_name)
        for sheet_name in workbook.sheetnames
    }
    best_score = max(ranked_scores.values(), default=0)

    options: list[dict[str, Any]] = []
    for position, sheet_name in enumerate(workbook.sheetnames):
        is_selected = sheet_name == selected_sheet
        is_recommended = ranked_scores[sheet_name] == best_score and best_score > 0
        badges: list[str] = []

        if is_recommended:
            badges.append("recommended")
        if is_selected and not is_recommended:
            badges.append("selected")

        display_name = sheet_name
        if badges:
            display_name = f"{sheet_name} ({', '.join(badges)})"

        options.append(
            {
                "name": sheet_name,
                "displayName": display_name,
                "recommended": is_recommended,
                "selected": is_selected,
                "position": position,
            }
        )

    return options


def pick_column(headers: list[str], family: str) -> str:
    aliases = HEADER_PATTERNS[family]
    scored = sorted(
        ((score_header(header, aliases), header) for header in headers),
        reverse=True,
    )
    return scored[0][1] if scored and scored[0][0] > 0 else ""


def extract_month_label(header: str) -> str:
    for token in reversed(header.split("_")):
        if token in MONTH_HEADER_LABELS:
            return MONTH_HEADER_LABELS[token]
    return ""


def is_positive_progress_marker(value: str) -> bool:
    normalized = normalize_text(value).lower().strip(" .")
    return normalized in POSITIVE_PROGRESS_MARKERS


def summarize_progress_periods(period_markers: dict[str, str]) -> str:
    completed_periods = [period for period, value in period_markers.items() if is_positive_progress_marker(value)]
    return ", ".join(completed_periods)


def infer_status(record: dict[str, str]) -> str:
    explicit = record.get("status", "")
    if explicit:
        return explicit

    combined = " ".join(
        normalize_text(record.get(key, ""))
        for key in ("progress_notes", "actual", "planned", "timeline", "activity")
    ).lower()

    if any(token in combined for token in ["delay", "delayed", "pending", "not yet", "postpone", "postponed"]):
        return "At Risk"

    if record.get("actual"):
        if any(token in combined for token in ["ongoing", "progress", "in progress", "started", "follow-up", "continue"]):
            return "In Progress"
        return "Completed"

    if any(token in combined for token in ["100%", "complete", "completed", "done", "finished", "conducted"]):
        return "Completed"
    if any(token in combined for token in ["ongoing", "progress", "in progress", "started"]):
        return "In Progress"
    return "Planned"


def is_header_continuation_row(values: list[str]) -> bool:
    tokens = {slugify_header(value) for value in values if value}
    return bool(tokens) and tokens.issubset(HEADER_CONTINUATION_TOKENS)


def parse_template_sections(pdf_file) -> list[str]:
    if not pdf_file:
        return DEFAULT_SECTION_ORDER

    try:
        reader = PdfReader(pdf_file)
        lines: list[str] = []
        for page in reader.pages[:3]:
            text = page.extract_text() or ""
            lines.extend(line.strip() for line in text.splitlines() if line.strip())

        headings: list[str] = []
        for line in lines:
            clean = re.sub(r"^[0-9.\-()\s]+", "", line).strip()
            if not clean:
                continue
            if len(clean) > 80:
                continue
            if clean.lower() in {heading.lower() for heading in headings}:
                continue
            alpha_ratio = sum(ch.isalpha() for ch in clean) / max(len(clean), 1)
            if alpha_ratio < 0.6:
                continue
            if clean.istitle() or clean.isupper() or clean.lower() in {
                heading.lower() for heading in DEFAULT_SECTION_ORDER
            }:
                headings.append(clean)

        return headings[:8] if len(headings) >= 4 else DEFAULT_SECTION_ORDER
    except (PdfReadError, OSError, ValueError):
        return DEFAULT_SECTION_ORDER


def workbook_to_records(workbook_file, worksheet_name: str) -> tuple[str, list[str], list[WorkplanRecord]]:
    workbook = load_workbook(workbook_file, data_only=True)
    active_sheet_name = resolve_sheet_name(workbook, worksheet_name)
    worksheet = workbook[active_sheet_name]
    rows = list(worksheet.iter_rows(values_only=True))

    if not rows:
        return active_sheet_name, workbook.sheetnames, []

    header_row_index, _ = find_header_row(rows)
    data_start_index, headers = build_headers(rows, header_row_index)
    data_rows = rows[data_start_index:]
    column_map = {family: pick_column(headers, family) for family in HEADER_PATTERNS}

    records: list[WorkplanRecord] = []
    current_section = "General Activities"
    previous_values = defaultdict(str)

    for row_offset, row in enumerate(data_rows, start=1):
        normalized_row = [normalize_text(cell) for cell in row]
        if not any(normalized_row):
            continue

        if is_header_continuation_row(normalized_row):
            continue

        non_empty = [value for value in normalized_row if value]
        if len(non_empty) == 1 and len(non_empty[0]) > 3:
            current_section = non_empty[0]
            continue

        row_dict = {
            headers[index]: normalized_row[index] if index < len(normalized_row) else ""
            for index in range(len(headers))
        }

        period_markers = {
            month_label: value
            for header, value in row_dict.items()
            if (month_label := extract_month_label(header)) and value
        }

        canonical = {}
        for family, header in column_map.items():
            canonical[family] = normalize_text(row_dict.get(header, "")) if header else ""

        if not canonical.get("actual"):
            canonical["actual"] = summarize_progress_periods(period_markers)

        if not canonical.get("timeline") and canonical.get("progress_notes"):
            canonical["timeline"] = canonical["progress_notes"]

        for key in ["odm", "output", "timeline"]:
            if canonical.get(key):
                previous_values[key] = canonical[key]
            elif previous_values[key]:
                canonical[key] = previous_values[key]

        activity = canonical.get("activity", "")
        if not activity:
            stitched = " | ".join(part for part in [canonical.get("planned", ""), canonical.get("progress_notes", "")] if part)
            activity = stitched or "Unnamed Activity"

        canonical["status"] = infer_status(canonical)
        if not canonical.get("odm"):
            canonical["odm"] = "Unassigned ODM"

        record = WorkplanRecord(
            odm=canonical.get("odm", "Unassigned ODM"),
            activity=activity,
            output=canonical.get("output", current_section) or current_section,
            status=canonical.get("status", "Planned"),
            progress_notes=canonical.get("progress_notes", ""),
            planned=canonical.get("planned", ""),
            actual=canonical.get("actual", ""),
            timeline=canonical.get("timeline", ""),
            section=current_section,
            source_row_number=data_start_index + row_offset + 1,
        )

        if any([record.activity, record.output, record.progress_notes, record.actual]):
            records.append(record)

    return active_sheet_name, workbook.sheetnames, records


def status_bucket(status: str) -> str:
    value = normalize_text(status).lower()
    if any(token in value for token in ["complete", "done", "finished", "100%"]):
        return "completed"
    if any(token in value for token in ["risk", "delay", "pending", "late"]):
        return "at_risk"
    if any(token in value for token in ["progress", "ongoing", "started"]):
        return "in_progress"
    return "planned"


def summarize_records(records: list[WorkplanRecord]) -> dict[str, int]:
    counters = Counter(status_bucket(record.status) for record in records)
    return {
        "total_activities": len(records),
        "completed": counters.get("completed", 0),
        "in_progress": counters.get("in_progress", 0),
        "at_risk": counters.get("at_risk", 0),
        "planned": counters.get("planned", 0),
    }


def top_outputs(records: list[WorkplanRecord]) -> list[str]:
    counts = Counter(record.output or record.section for record in records)
    return [name for name, _ in counts.most_common(3)]


def build_key_achievements(records: list[WorkplanRecord]) -> list[str]:
    achievements: list[str] = []
    for record in records:
        bucket = status_bucket(record.status)
        if bucket in {"completed", "in_progress"}:
            sentence = record.activity
            if record.output:
                sentence = f"{sentence} under {record.output}"
            if record.progress_notes:
                sentence = f"{sentence} — {record.progress_notes}"
            achievements.append(sentence)
    return achievements[:6] or ["No achievement narrative could be inferred from the uploaded workbook yet."]


def build_challenges(records: list[WorkplanRecord]) -> list[str]:
    challenges = []
    for record in records:
        if status_bucket(record.status) == "at_risk":
            note = record.progress_notes or record.actual or record.planned or "Requires follow-up"
            challenges.append(f"{record.activity} — {note}")
    return challenges[:5] or ["No explicit challenges were detected in the selected worksheet."]


def build_next_steps(records: list[WorkplanRecord]) -> list[str]:
    next_steps = []
    for record in records:
        if status_bucket(record.status) in {"planned", "at_risk", "in_progress"}:
            action = record.activity
            if record.timeline:
                action = f"{action} ({record.timeline})"
            next_steps.append(action)
    return next_steps[:6] or ["Continue implementation and update activity statuses in the workplan workbook."]


def build_report(title: str, subtitle: str, records: list[WorkplanRecord], section_order: list[str]) -> dict[str, Any]:
    metrics = summarize_records(records)
    outputs = top_outputs(records)
    intro = (
        f"{title} covers {metrics['total_activities']} tracked activities. "
        f"{metrics['completed']} activities appear completed, {metrics['in_progress']} are in progress, "
        f"and {metrics['at_risk']} require attention."
    )
    if outputs:
        intro += f" The most active workstreams were {', '.join(outputs)}."

    narrative = {
        "Executive Summary": [intro],
        "Background and Context": [subtitle],
        "Progress Description by Output and Activity": [
            {
                "heading": output,
                "items": [
                    {
                        "activity": record.activity,
                        "status": record.status,
                        "notes": record.progress_notes or record.actual or record.planned,
                        "timeline": record.timeline,
                    }
                    for record in records
                    if (record.output or record.section) == output
                ][:8],
            }
            for output in outputs or ["General Activities"]
        ],
        "Key Achievements": build_key_achievements(records),
        "Challenges Encountered": build_challenges(records),
        "Recommendations and Next Steps": build_next_steps(records),
        "Conclusion": [
            "This draft was generated dynamically from the uploaded workplan and can be refined further using the optional progress report template PDF."
        ],
    }

    ordered_sections = []
    for section in section_order:
        ordered_sections.append(
            {
                "title": section,
                "content": narrative.get(section, ["Section reserved for project-specific narrative."]),
            }
        )

    return {
        "title": title,
        "subtitle": subtitle,
        "metrics": metrics,
        "sections": ordered_sections,
    }


def build_reports(records: list[WorkplanRecord], sheet_name: str, section_order: list[str]) -> dict[str, Any]:
    by_odm: dict[str, list[WorkplanRecord]] = defaultdict(list)
    for record in records:
        by_odm[record.odm].append(record)

    consolidated = build_report(
        title=f"Overall Monthly Progress Report — {sheet_name}",
        subtitle="Consolidated automatically from all ODM activities found in the selected worksheet.",
        records=records,
        section_order=section_order,
    )

    individual = {
        odm: build_report(
            title=f"Monthly Progress Report — {odm}",
            subtitle=f"Auto-generated from worksheet {sheet_name} for {odm}.",
            records=odm_records,
            section_order=section_order,
        )
        for odm, odm_records in sorted(by_odm.items())
    }

    return {
        "consolidated": consolidated,
        "individual": individual,
        "summary": {
            "odm_count": len(individual),
            **summarize_records(records),
        },
    }


def report_to_docx_bytes(title: str, report: dict[str, Any]) -> io.BytesIO:
    document = Document()
    document.add_heading(title, level=1)
    subtitle = report.get("subtitle")
    if subtitle:
        document.add_paragraph(subtitle)

    metrics = report.get("metrics", {})
    if metrics:
        document.add_paragraph(
            " | ".join(
                [
                    f"Total Activities: {metrics.get('total_activities', 0)}",
                    f"Completed: {metrics.get('completed', 0)}",
                    f"In Progress: {metrics.get('in_progress', 0)}",
                    f"At Risk: {metrics.get('at_risk', 0)}",
                ]
            )
        )

    for section in report.get("sections", []):
        document.add_heading(section.get("title", "Section"), level=2)
        content = section.get("content", [])
        for block in content:
            if isinstance(block, str):
                document.add_paragraph(block)
            elif isinstance(block, dict):
                document.add_paragraph(block.get("heading", "Details"), style="List Bullet")
                for item in block.get("items", []):
                    details = item.get("activity", "")
                    status = item.get("status", "")
                    notes = item.get("notes", "")
                    timeline = item.get("timeline", "")
                    line = f"{details} [{status}]"
                    if notes:
                        line += f" — {notes}"
                    if timeline:
                        line += f" ({timeline})"
                    document.add_paragraph(line, style="List Bullet 2")

    buffer = io.BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer


def report_to_pdf_bytes(title: str, report: dict[str, Any]) -> io.BytesIO:
    buffer = io.BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=18 * mm,
        bottomMargin=18 * mm,
        title=title,
    )

    styles = getSampleStyleSheet()
    title_style = styles["Title"]
    heading_style = styles["Heading2"]
    body_style = styles["BodyText"]
    body_style.spaceAfter = 8
    body_style.leading = 15

    subtle_style = ParagraphStyle(
        "Subtle",
        parent=body_style,
        textColor=colors.HexColor("#475569"),
        fontSize=9,
        leading=13,
        spaceAfter=10,
    )

    bullet_style = ParagraphStyle(
        "BulletBody",
        parent=body_style,
        leftIndent=4,
        bulletIndent=0,
        spaceBefore=2,
        spaceAfter=4,
    )

    story = [Paragraph(title, title_style)]

    subtitle = report.get("subtitle")
    if subtitle:
        story.append(Paragraph(subtitle, subtle_style))
        story.append(Spacer(1, 4))

    metrics = report.get("metrics", {})
    if metrics:
        metric_line = " &nbsp;&nbsp;|&nbsp;&nbsp; ".join(
            [
                f"Total Activities: {metrics.get('total_activities', 0)}",
                f"Completed: {metrics.get('completed', 0)}",
                f"In Progress: {metrics.get('in_progress', 0)}",
                f"At Risk: {metrics.get('at_risk', 0)}",
            ]
        )
        story.append(Paragraph(metric_line, subtle_style))
        story.append(Spacer(1, 6))

    for section in report.get("sections", []):
        story.append(Paragraph(section.get("title", "Section"), heading_style))
        content = section.get("content", [])
        for block in content:
            if isinstance(block, str):
                story.append(Paragraph(block, body_style))
                continue

            if isinstance(block, dict):
                heading = block.get("heading", "Details")
                story.append(Paragraph(f"<b>{heading}</b>", body_style))

                items = []
                for item in block.get("items", []):
                    details = item.get("activity", "")
                    status = item.get("status", "")
                    notes = item.get("notes", "")
                    timeline = item.get("timeline", "")

                    line = details
                    if status:
                        line += f" [{status}]"
                    if notes:
                        line += f" — {notes}"
                    if timeline:
                        line += f" ({timeline})"

                    items.append(ListItem(Paragraph(line, bullet_style)))

                if items:
                    story.append(
                        ListFlowable(
                            items,
                            bulletType="bullet",
                            start="circle",
                            leftPadding=12,
                        )
                    )

        story.append(Spacer(1, 8))

    document.build(story)
    buffer.seek(0)
    return buffer


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/healthz")
def healthz():
    return jsonify(
        {
            "status": "ok",
            "databaseConfigured": database_configured(),
            "databaseDriverAvailable": database_driver_available(),
            "databaseBackend": DEFAULT_DATA_BACKEND,
        }
    )


@app.get("/api/dashboard/overview")
def dashboard_overview():
    if not use_database_backend():
        return jsonify(
            {
                "summary": {"totalActivities": 0, "completed": 0, "inProgress": 0, "atRisk": 0, "planned": 0},
                "trend": [],
                "outputMix": [],
                "recentActivities": [],
                "nextSteps": [],
                "dataOps": {"imports": 0, "worksheets": 0, "loadedBatches": 0, "records": 0, "freshness": "Database backend not configured", "distribution": []},
            }
        )

    return jsonify(fetch_dashboard_overview())


@app.get("/api/master-plan/files")
def master_plan_files():
    role = get_master_plan_role()
    page, page_size, search_term = get_pagination_params()
    if use_database_backend():
        return jsonify(database_master_plan_payload("", "", role, page, page_size, search_term))

    file_map = get_master_plan_file_map()
    if not file_map:
        return jsonify({"error": "No configured master plan files were found in resources/."}), 404

    selected_file_name = next(iter(file_map.keys()))
    return jsonify(master_plan_payload(selected_file_name, "", role, page, page_size, search_term))


@app.get("/api/master-plan/records")
def master_plan_records():
    file_name = request.args.get("file", "")
    sheet_name = request.args.get("sheet", "")
    role = get_master_plan_role()
    page, page_size, search_term = get_pagination_params()

    try:
        if use_database_backend():
            payload = database_master_plan_payload(file_name, sheet_name, role, page, page_size, search_term)
        else:
            payload = master_plan_payload(file_name, sheet_name, role, page, page_size, search_term)
        return jsonify(payload)
    except FileNotFoundError as error:
        return jsonify({"error": str(error)}), 404


@app.post("/api/master-plan/records")
def create_master_plan_record():
    payload = request.get_json(silent=True) or {}
    file_name = normalize_text(payload.get("fileName", ""))
    sheet_name = normalize_text(payload.get("sheetName", ""))
    values = payload.get("values") or {}
    role = get_master_plan_role()

    permissions = get_master_plan_permissions(role, file_name, sheet_name)
    if not permissions["canCreate"]:
        return jsonify({"error": "Your role does not allow creating records."}), 403

    if not isinstance(values, dict):
        return jsonify({"error": "The values payload must be an object."}), 400

    if use_database_backend():
        result = create_database_master_plan_record(file_name, sheet_name, values)
        return jsonify(
            {
                "message": "Master plan record created successfully.",
                "rowNumber": result["id"],
                "fileName": result["selectedFile"],
                "sheetName": result["selectedSheet"],
            }
        )

    try:
        selected_file_name, file_path = resolve_master_plan_path(file_name)
    except FileNotFoundError as error:
        return jsonify({"error": str(error)}), 404

    workbook = load_workbook(file_path)
    active_sheet_name = resolve_sheet_name(workbook, sheet_name)
    worksheet = workbook[active_sheet_name]
    _, headers = build_master_plan_headers(worksheet)

    if not headers:
        return jsonify({"error": "No editable header row was detected in the selected worksheet."}), 400

    insert_row_number = worksheet.max_row + 1
    for header in headers:
        raw_value = values.get(header["key"], "")
        worksheet.cell(row=insert_row_number, column=header["columnIndex"]).value = normalize_text(raw_value)

    workbook.save(file_path)

    return jsonify(
        {
            "message": "Master plan record created successfully.",
            "rowNumber": insert_row_number,
            "fileName": selected_file_name,
            "sheetName": active_sheet_name,
        }
    )


@app.put("/api/master-plan/records/<int:row_number>")
def update_master_plan_record(row_number: int):
    payload = request.get_json(silent=True) or {}
    file_name = normalize_text(payload.get("fileName", ""))
    sheet_name = normalize_text(payload.get("sheetName", ""))
    values = payload.get("values") or {}
    role = get_master_plan_role()

    permissions = get_master_plan_permissions(role, file_name, sheet_name)
    if not permissions["canUpdate"]:
        return jsonify({"error": "Your role does not allow updating records."}), 403

    if not isinstance(values, dict):
        return jsonify({"error": "The values payload must be an object."}), 400

    if use_database_backend():
        try:
            update_database_master_plan_record(row_number, values)
        except FileNotFoundError as error:
            return jsonify({"error": str(error)}), 404

        return jsonify(
            {
                "message": "Master plan record updated successfully.",
                "rowNumber": row_number,
                "fileName": file_name,
                "sheetName": sheet_name,
            }
        )

    try:
        selected_file_name, file_path = resolve_master_plan_path(file_name)
    except FileNotFoundError as error:
        return jsonify({"error": str(error)}), 404

    workbook = load_workbook(file_path)
    active_sheet_name = resolve_sheet_name(workbook, sheet_name)
    worksheet = workbook[active_sheet_name]
    header_row_number, headers = build_master_plan_headers(worksheet)

    if row_number <= header_row_number or row_number > worksheet.max_row:
        return jsonify({"error": "The selected row is outside the editable data range."}), 400

    for header in headers:
        if header["key"] in values:
            worksheet.cell(row=row_number, column=header["columnIndex"]).value = normalize_text(values.get(header["key"], ""))

    workbook.save(file_path)

    return jsonify(
        {
            "message": "Master plan record updated successfully.",
            "rowNumber": row_number,
            "fileName": selected_file_name,
            "sheetName": active_sheet_name,
        }
    )


@app.put("/api/master-plan/records/batch")
def update_master_plan_records_batch():
    payload = request.get_json(silent=True) or {}
    file_name = normalize_text(payload.get("fileName", ""))
    sheet_name = normalize_text(payload.get("sheetName", ""))
    edits = payload.get("edits") or []
    role = get_master_plan_role()

    permissions = get_master_plan_permissions(role, file_name, sheet_name)
    if not permissions["canUpdate"]:
        return jsonify({"error": "Your role does not allow updating records."}), 403

    if not isinstance(edits, list) or not edits:
        return jsonify({"error": "The edits payload must be a non-empty array."}), 400

    if use_database_backend():
        updated_rows = 0
        updated_cells = 0
        for item in edits:
            if not isinstance(item, dict):
                return jsonify({"error": "Each edit item must be an object."}), 400

            row_number = item.get("rowNumber")
            values = item.get("values")
            if not isinstance(row_number, int):
                return jsonify({"error": "Each edit item requires an integer rowNumber."}), 400
            if not isinstance(values, dict) or not values:
                continue

            try:
                update_database_master_plan_record(row_number, values)
            except FileNotFoundError as error:
                return jsonify({"error": str(error)}), 404

            updated_rows += 1
            updated_cells += len(values)

        return jsonify(
            {
                "message": "Batch updates applied successfully.",
                "updatedRows": updated_rows,
                "updatedCells": updated_cells,
                "fileName": file_name,
                "sheetName": sheet_name,
            }
        )

    try:
        selected_file_name, file_path = resolve_master_plan_path(file_name)
    except FileNotFoundError as error:
        return jsonify({"error": str(error)}), 404

    workbook = load_workbook(file_path)
    active_sheet_name = resolve_sheet_name(workbook, sheet_name)
    worksheet = workbook[active_sheet_name]
    header_row_number, headers = build_master_plan_headers(worksheet)
    key_to_column = {header["key"]: header["columnIndex"] for header in headers}

    updated_rows = 0
    updated_cells = 0

    for item in edits:
        if not isinstance(item, dict):
            return jsonify({"error": "Each edit item must be an object."}), 400

        row_number = item.get("rowNumber")
        values = item.get("values")

        if not isinstance(row_number, int):
            return jsonify({"error": "Each edit item requires an integer rowNumber."}), 400

        if row_number <= header_row_number or row_number > worksheet.max_row:
            return jsonify({"error": f"Row {row_number} is outside the editable data range."}), 400

        if not isinstance(values, dict) or not values:
            continue

        row_changed = False
        for key, raw_value in values.items():
            column_index = key_to_column.get(key)
            if not column_index:
                continue

            worksheet.cell(row=row_number, column=column_index).value = normalize_text(raw_value)
            row_changed = True
            updated_cells += 1

        if row_changed:
            updated_rows += 1

    workbook.save(file_path)

    return jsonify(
        {
            "message": "Batch updates applied successfully.",
            "updatedRows": updated_rows,
            "updatedCells": updated_cells,
            "fileName": selected_file_name,
            "sheetName": active_sheet_name,
        }
    )


@app.delete("/api/master-plan/records/<int:row_number>")
def delete_master_plan_record(row_number: int):
    file_name = request.args.get("fileName", "")
    sheet_name = request.args.get("sheetName", "")
    role = get_master_plan_role()

    if use_database_backend():
        can_delete, reason = can_delete_for_file_sheet(role, normalize_text(file_name) or "Manual Entry", normalize_text(sheet_name) or DEFAULT_WORKSHEET_PREFERENCE)
        if not can_delete:
            return jsonify({"error": reason or "Delete is restricted for this role."}), 403

        deleted = delete_database_master_plan_record(row_number)
        if not deleted:
            return jsonify({"error": "Database workplan record was not found."}), 404

        return jsonify(
            {
                "message": "Master plan record deleted successfully.",
                "rowNumber": row_number,
                "fileName": file_name,
                "sheetName": sheet_name,
            }
        )

    try:
        selected_file_name, file_path = resolve_master_plan_path(file_name)
    except FileNotFoundError as error:
        return jsonify({"error": str(error)}), 404

    workbook = load_workbook(file_path)
    active_sheet_name = resolve_sheet_name(workbook, sheet_name)
    worksheet = workbook[active_sheet_name]
    header_row_number, _ = build_master_plan_headers(worksheet)

    can_delete, reason = can_delete_for_file_sheet(role, selected_file_name, active_sheet_name)
    if not can_delete:
        return jsonify({"error": reason or "Delete is restricted for this role."}), 403

    if row_number <= header_row_number or row_number > worksheet.max_row:
        return jsonify({"error": "The selected row is outside the editable data range."}), 400

    worksheet.delete_rows(row_number, 1)
    workbook.save(file_path)

    return jsonify(
        {
            "message": "Master plan record deleted successfully.",
            "rowNumber": row_number,
            "fileName": selected_file_name,
            "sheetName": active_sheet_name,
        }
    )


@app.post("/api/workbook/sheets")
def inspect_workbook_sheets():
    workbook = request.files.get("workbook")
    preferred_name = request.form.get("preferred_name", "Overall-Workplan-June-2026")

    if not workbook or not workbook.filename:
        return jsonify({"error": "Please upload an Excel workbook first."}), 400

    parsed_workbook = load_workbook(workbook, data_only=True, read_only=True)
    selected_sheet = resolve_sheet_name(parsed_workbook, preferred_name)
    sheet_options = build_sheet_options(parsed_workbook, preferred_name, selected_sheet)

    return jsonify(
        {
            "availableSheets": sheet_options,
            "selectedSheet": selected_sheet,
        }
    )


@app.post("/api/generate")
def generate_report():
    workbook = request.files.get("workbook")
    template_pdf = request.files.get("template_pdf")
    worksheet_name = request.form.get("worksheet_name", "Overall-Workplan-June-2026")

    if not workbook or not workbook.filename:
        return jsonify({"error": "Please upload an Excel workbook first."}), 400

    workbook_result = workbook_to_records(workbook, worksheet_name)
    active_sheet_name = workbook_result[0]
    records = workbook_result[2]
    workbook.stream.seek(0)
    parsed_workbook = load_workbook(workbook, data_only=True, read_only=True)
    section_order = parse_template_sections(template_pdf)
    report_bundle = build_reports(records, active_sheet_name, section_order)
    sheet_options = build_sheet_options(parsed_workbook, worksheet_name, active_sheet_name)

    import_result = None
    if database_driver_available() and database_configured():
        workbook.stream.seek(0)
        import_result = ingest_workbook_bytes_to_database(
            workbook.read(),
            workbook.filename,
            active_sheet_name,
            section_order,
        )

    return jsonify(
        {
            "availableSheets": sheet_options,
            "selectedSheet": active_sheet_name,
            "templateSections": section_order,
            "recordsDetected": len(records),
            "databaseImport": import_result,
            **report_bundle,
        }
    )


@app.post("/api/export/docx")
def export_docx():
    payload = request.get_json(silent=True) or {}
    title = payload.get("title", "Monthly Progress Report")
    report = payload.get("report")
    if not report:
        return jsonify({"error": "No report payload was provided for export."}), 400

    buffer = report_to_docx_bytes(title, report)
    safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "-", title).strip("-") or "monthly-progress-report"
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"{safe_name}.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.post("/api/export/pdf")
def export_pdf():
    payload = request.get_json(silent=True) or {}
    title = payload.get("title", "Monthly Progress Report")
    report = payload.get("report")
    if not report:
        return jsonify({"error": "No report payload was provided for export."}), 400

    buffer = report_to_pdf_bytes(title, report)
    safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "-", title).strip("-") or "monthly-progress-report"
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"{safe_name}.pdf",
        mimetype="application/pdf",
    )


if __name__ == "__main__":
    app.run(debug=True)
