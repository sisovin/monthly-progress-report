# Workbook → Relational Import Mapping

This mapping is generated from the current parser in `ReportGenerator.py`:

- `resolve_sheet_name`
- `find_header_row` + `build_headers`
- `pick_column`
- `workbook_to_records`
- `infer_status` + `status_bucket`

---

## 1) Sheet-level mapping

### Input

- Uploaded Excel workbook (`/api/workbook/sheets`, `/api/generate`)
- Preferred worksheet name (default: `Overall-Workplan-June-2026`)

### Target tables

1. `import_batch`
2. `workbook_sheet_option`
3. `workplan_record` (selected sheet only)

### Rules

1. Parser chooses `selected_sheet_name` using `resolve_sheet_name`:
   - exact name match,
   - slug-equivalent match,
   - preferred slug contains match,
   - token-based scoring across all sheets.

2. All workbook sheets are inserted into `workbook_sheet_option` with:
   - `sheet_name`,
   - `display_name`,
   - `is_recommended`,
   - `is_selected`,
   - `sheet_position`.

3. Only the selected sheet is parsed into row-level `workplan_record` rows.

---

## 2) Header family detection (dynamic column binding)

The parser does **not** require fixed Excel column names; it maps columns by alias families.

| Canonical family | Header aliases used for matching |
| --- | --- |
| `odm` | odm, od manager, manager, owner, responsible, person in charge |
| `activity` | activity, task, workplan, action, description, intervention |
| `output` | output, sub output, result area, component, category |
| `status` | status, progress, achievement, result, completion |
| `progress_notes` | remark, comments, note, narrative, details, update |
| `planned` | plan, planned, target, june, month plan |
| `actual` | actual, done, completed, achieved |
| `timeline` | date, timeline, schedule, period, week |

Header processing details:

- Header row is auto-detected from top rows.
- Multi-row headers are merged (continuation rows supported).
- Best matching column for each family is selected by score.

---

## 3) Row-level mapping into `workplan_record`

## Source sheet row classification

A row is treated as:

1. **Blank row**: skipped.
2. **Header continuation row**: skipped.
3. **Section row**: if exactly one non-empty cell (length > 3), updates current `section` context; no record inserted.
4. **Data row**: transformed and inserted.

## Field mapping (selected-sheet data row)

| `workplan_record` column | Source | Transformation logic |
| --- | --- | --- |
| `import_batch_id` | import context | FK to upload batch |
| `sheet_name` | selected worksheet | exact selected sheet name |
| `source_row_number` | physical row (recommended) | row number in worksheet (if captured by importer) |
| `odm` | matched `odm` column | if empty: forward-fill previous non-empty ODM; if still empty: `Unassigned ODM` |
| `activity` | matched `activity` column | if empty: `planned + ' \| ' + progress_notes`; if still empty: `Unnamed Activity` |
| `output` | matched `output` column | if empty: current section label |
| `status` | matched `status` column | if empty: inferred by `infer_status` |
| `progress_notes` | matched `progress_notes` column | direct normalized text |
| `planned` | matched `planned` column | direct normalized text |
| `actual` | matched `actual` column | if empty: month-marker summary (Jan..Dec columns with positive markers) |
| `timeline` | matched `timeline` column | if empty and `progress_notes` exists: set to `progress_notes`; also forward-filled |
| `section` | section context | from latest section row encountered |
| `status_bucket` | derived | `completed` / `in_progress` / `at_risk` / `planned` |

---

## 4) Month-marker extraction into `actual`

When canonical `actual` is empty:

1. Parser scans merged headers for month tokens (`jan...dec`).
2. For each month column, if value is a positive marker (`x`, `✓`, `✔`, `done`, `yes`, `y`, `1`), month is marked complete.
3. `actual` becomes a comma-separated month list (example: `Jan, Feb, Mar`).

---

## 5) Status inference used when status column is missing

If explicit `status` is missing:

1. If combined text contains delay signals (`delay`, `pending`, `postponed`, etc.) → `At Risk`.
2. If `actual` exists:
   - with ongoing signals (`ongoing`, `in progress`, etc.) → `In Progress`;
   - otherwise → `Completed`.
3. If combined text contains completion signals (`100%`, `complete`, `done`) → `Completed`.
4. If ongoing signals present → `In Progress`.
5. Else → `Planned`.

Then `status_bucket` is derived:

- `completed`, `in_progress`, `at_risk`, `planned`.

---

## 6) Minimal ETL sequence

1. Insert one row into `import_batch`.
2. Insert all sheet options into `workbook_sheet_option`.
3. Parse selected sheet and insert transformed rows into `workplan_record`.
4. Query `v_import_summary` (optional) for API summary.

---

## 7) Notes for exact reproducibility

To keep imports exactly aligned with app behavior:

- Reuse the same header alias families and scoring.
- Reuse the same section-row detection rule.
- Reuse forward-fill behavior for `odm`, `output`, `timeline`.
- Reuse `actual` month-marker defaulting and status inference.
