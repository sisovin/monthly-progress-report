-- ETL UPSERT SCRIPT (MySQL 8.0+)
-- Purpose:
--   1) Upsert normalized dimensions
--   2) Upsert fact_workplan_record using INSERT ... ON DUPLICATE KEY UPDATE
--   3) Update import_batch counters/status
--
-- Prerequisites:
--   - Run docs/mysql_schema.sql first
--   - Load parser output into stg_parsed_workplan_record (defined below)

USE monthly_progress_report;

SET NAMES utf8mb4;

-- -----------------------------------------------------------------------------
-- Parser-level staging table (canonical row payload before dim/fact loading)
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS stg_parsed_workplan_record (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  import_batch_id BIGINT UNSIGNED NOT NULL,
  workbook_sheet_option_id BIGINT UNSIGNED NOT NULL,
  source_row_number INT UNSIGNED NULL,

  odm_name VARCHAR(255) NOT NULL,
  output_name VARCHAR(255) NOT NULL,
  section_name VARCHAR(255) NOT NULL,
  status_name VARCHAR(100) NOT NULL,
  status_bucket ENUM('completed', 'in_progress', 'at_risk', 'planned') NULL,

  activity_text TEXT NOT NULL,
  progress_notes_text TEXT NULL,
  planned_text TEXT NULL,
  actual_text TEXT NULL,
  timeline_text VARCHAR(255) NULL,

  source_payload_json JSON NULL,
  parser_record_sha256 CHAR(64) NULL,

  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (id),
  UNIQUE KEY uk_stg_parsed_dedupe (import_batch_id, workbook_sheet_option_id, source_row_number),
  KEY idx_stg_parsed_batch (import_batch_id),
  CONSTRAINT fk_stg_parsed_batch
    FOREIGN KEY (import_batch_id) REFERENCES import_batch(id)
    ON DELETE CASCADE,
  CONSTRAINT fk_stg_parsed_sheet
    FOREIGN KEY (workbook_sheet_option_id) REFERENCES workbook_sheet_option(id)
    ON DELETE CASCADE
) ENGINE=InnoDB;

START TRANSACTION;

-- -----------------------------------------------------------------------------
-- 1) UPSERT dimensions
-- -----------------------------------------------------------------------------
INSERT INTO dim_odm (odm_name, odm_slug)
SELECT DISTINCT
  TRIM(s.odm_name) AS odm_name,
  LOWER(REPLACE(TRIM(s.odm_name), ' ', '-')) AS odm_slug
FROM stg_parsed_workplan_record s
WHERE TRIM(COALESCE(s.odm_name, '')) <> ''
ON DUPLICATE KEY UPDATE
  odm_slug = VALUES(odm_slug),
  updated_at = CURRENT_TIMESTAMP;

INSERT INTO dim_output (output_name, output_slug)
SELECT DISTINCT
  TRIM(s.output_name) AS output_name,
  LOWER(REPLACE(TRIM(s.output_name), ' ', '-')) AS output_slug
FROM stg_parsed_workplan_record s
WHERE TRIM(COALESCE(s.output_name, '')) <> ''
ON DUPLICATE KEY UPDATE
  output_slug = VALUES(output_slug),
  updated_at = CURRENT_TIMESTAMP;

INSERT INTO dim_section (section_name, section_slug)
SELECT DISTINCT
  TRIM(s.section_name) AS section_name,
  LOWER(REPLACE(TRIM(s.section_name), ' ', '-')) AS section_slug
FROM stg_parsed_workplan_record s
WHERE TRIM(COALESCE(s.section_name, '')) <> ''
ON DUPLICATE KEY UPDATE
  section_slug = VALUES(section_slug),
  updated_at = CURRENT_TIMESTAMP;

INSERT INTO dim_status (status_name, status_bucket)
SELECT DISTINCT
  TRIM(s.status_name) AS status_name,
  COALESCE(
    s.status_bucket,
    CASE
      WHEN LOWER(TRIM(s.status_name)) REGEXP 'complete|done|finished|100%' THEN 'completed'
      WHEN LOWER(TRIM(s.status_name)) REGEXP 'progress|ongoing|started' THEN 'in_progress'
      WHEN LOWER(TRIM(s.status_name)) REGEXP 'risk|delay|pending|late|postpone' THEN 'at_risk'
      ELSE 'planned'
    END
  ) AS status_bucket
FROM stg_parsed_workplan_record s
WHERE TRIM(COALESCE(s.status_name, '')) <> ''
ON DUPLICATE KEY UPDATE
  status_bucket = VALUES(status_bucket),
  updated_at = CURRENT_TIMESTAMP;

-- -----------------------------------------------------------------------------
-- 2) UPSERT fact table
-- -----------------------------------------------------------------------------
INSERT INTO fact_workplan_record (
  import_batch_id,
  workbook_sheet_option_id,
  staging_row_id,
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
)
SELECT
  s.import_batch_id,
  s.workbook_sheet_option_id,
  wr.id AS staging_row_id,
  s.source_row_number,
  d_odm.id AS odm_id,
  d_output.id AS output_id,
  d_section.id AS section_id,
  d_status.id AS status_id,
  s.activity_text,
  s.progress_notes_text,
  s.planned_text,
  s.actual_text,
  s.timeline_text,
  COALESCE(
    s.source_payload_json,
    JSON_OBJECT(
      'odm', s.odm_name,
      'output', s.output_name,
      'section', s.section_name,
      'status', s.status_name,
      'activity', s.activity_text,
      'progress_notes', s.progress_notes_text,
      'planned', s.planned_text,
      'actual', s.actual_text,
      'timeline', s.timeline_text
    )
  ) AS source_payload_json,
  COALESCE(
    s.parser_record_sha256,
    LOWER(SHA2(
      CONCAT_WS(
        '|',
        s.import_batch_id,
        s.workbook_sheet_option_id,
        COALESCE(s.source_row_number, 0),
        TRIM(s.odm_name),
        TRIM(s.output_name),
        TRIM(s.section_name),
        TRIM(s.status_name),
        COALESCE(s.activity_text, ''),
        COALESCE(s.progress_notes_text, ''),
        COALESCE(s.planned_text, ''),
        COALESCE(s.actual_text, ''),
        COALESCE(s.timeline_text, '')
      ),
      256
    ))
  ) AS record_sha256
FROM stg_parsed_workplan_record s
JOIN dim_odm d_odm
  ON d_odm.odm_name = TRIM(s.odm_name)
JOIN dim_output d_output
  ON d_output.output_name = TRIM(s.output_name)
JOIN dim_section d_section
  ON d_section.section_name = TRIM(s.section_name)
JOIN dim_status d_status
  ON d_status.status_name = TRIM(s.status_name)
LEFT JOIN stg_workbook_row wr
  ON wr.import_batch_id = s.import_batch_id
 AND wr.workbook_sheet_option_id = s.workbook_sheet_option_id
 AND wr.source_row_number = COALESCE(s.source_row_number, wr.source_row_number)
ON DUPLICATE KEY UPDATE
  staging_row_id = VALUES(staging_row_id),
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
  updated_at = CURRENT_TIMESTAMP;

-- -----------------------------------------------------------------------------
-- 3) Batch-level post-load updates
-- -----------------------------------------------------------------------------
UPDATE import_batch b
JOIN (
  SELECT import_batch_id, COUNT(*) AS cnt
  FROM fact_workplan_record
  GROUP BY import_batch_id
) x ON x.import_batch_id = b.id
SET b.records_detected = x.cnt,
    b.etl_status = 'loaded',
    b.started_at = COALESCE(b.started_at, b.created_at),
    b.completed_at = CURRENT_TIMESTAMP,
    b.updated_at = CURRENT_TIMESTAMP;

COMMIT;

-- Optional cleanup (uncomment if parser staging should be cleared after load)
-- DELETE FROM stg_parsed_workplan_record WHERE import_batch_id = ?;
