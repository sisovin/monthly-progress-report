-- MIGRATION SCRIPT: flat model -> normalized model (MySQL 8.0+)
-- Source (old schema):
--   import_batch, workbook_sheet_option, workplan_record
--
-- Target (new schema):
--   import_batch (+ audit columns), workbook_sheet_option (+ snapshots),
--   stg_workbook_row, dim_*, fact_workplan_record, v_import_summary
--
-- Notes:
--   - This script is idempotent where possible.
--   - It keeps legacy workplan_record table intact.

USE monthly_progress_report;

SET NAMES utf8mb4;

START TRANSACTION;

-- -----------------------------------------------------------------------------
-- 1) Extend existing import_batch/workbook_sheet_option with new audit columns
-- -----------------------------------------------------------------------------
ALTER TABLE import_batch
  ADD COLUMN IF NOT EXISTS source_file_sha256 CHAR(64) NULL AFTER source_filename,
  ADD COLUMN IF NOT EXISTS etl_status ENUM('received', 'parsed', 'loaded', 'failed') NOT NULL DEFAULT 'received' AFTER records_detected,
  ADD COLUMN IF NOT EXISTS etl_version VARCHAR(50) NOT NULL DEFAULT 'v1' AFTER etl_status,
  ADD COLUMN IF NOT EXISTS error_message TEXT NULL AFTER etl_version,
  ADD COLUMN IF NOT EXISTS started_at DATETIME NULL AFTER created_at,
  ADD COLUMN IF NOT EXISTS completed_at DATETIME NULL AFTER started_at,
  ADD COLUMN IF NOT EXISTS updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP AFTER completed_at;

ALTER TABLE workbook_sheet_option
  ADD COLUMN IF NOT EXISTS source_sheet_snapshot_json JSON NULL AFTER sheet_position,
  ADD COLUMN IF NOT EXISTS updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP AFTER created_at;

-- -----------------------------------------------------------------------------
-- 2) Create new normalized/staging tables if missing
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS stg_workbook_row (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  import_batch_id BIGINT UNSIGNED NOT NULL,
  workbook_sheet_option_id BIGINT UNSIGNED NOT NULL,
  source_row_number INT UNSIGNED NOT NULL,
  raw_row_json JSON NOT NULL,
  raw_row_sha256 CHAR(64) NOT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  UNIQUE KEY uk_stage_row_hash (import_batch_id, workbook_sheet_option_id, source_row_number, raw_row_sha256),
  KEY idx_stage_batch_sheet_row (import_batch_id, workbook_sheet_option_id, source_row_number),
  CONSTRAINT fk_stg_row_batch
    FOREIGN KEY (import_batch_id) REFERENCES import_batch(id)
    ON DELETE CASCADE,
  CONSTRAINT fk_stg_row_sheet
    FOREIGN KEY (workbook_sheet_option_id) REFERENCES workbook_sheet_option(id)
    ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS dim_odm (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  odm_name VARCHAR(255) NOT NULL,
  odm_slug VARCHAR(255) NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  UNIQUE KEY uk_dim_odm_name (odm_name),
  KEY idx_dim_odm_slug (odm_slug)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS dim_output (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  output_name VARCHAR(255) NOT NULL,
  output_slug VARCHAR(255) NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  UNIQUE KEY uk_dim_output_name (output_name),
  KEY idx_dim_output_slug (output_slug)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS dim_section (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  section_name VARCHAR(255) NOT NULL,
  section_slug VARCHAR(255) NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  UNIQUE KEY uk_dim_section_name (section_name),
  KEY idx_dim_section_slug (section_slug)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS dim_status (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  status_name VARCHAR(100) NOT NULL,
  status_bucket ENUM('completed', 'in_progress', 'at_risk', 'planned') NOT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  UNIQUE KEY uk_dim_status_name (status_name),
  KEY idx_dim_status_bucket (status_bucket)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS fact_workplan_record (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  import_batch_id BIGINT UNSIGNED NOT NULL,
  workbook_sheet_option_id BIGINT UNSIGNED NOT NULL,
  staging_row_id BIGINT UNSIGNED NULL,
  source_row_number INT UNSIGNED NULL,

  odm_id BIGINT UNSIGNED NOT NULL,
  output_id BIGINT UNSIGNED NOT NULL,
  section_id BIGINT UNSIGNED NOT NULL,
  status_id BIGINT UNSIGNED NOT NULL,

  activity_text TEXT NOT NULL,
  progress_notes_text TEXT NULL,
  planned_text TEXT NULL,
  actual_text TEXT NULL,
  timeline_text VARCHAR(255) NULL,

  source_payload_json JSON NULL,
  record_sha256 CHAR(64) NOT NULL,

  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (id),
  UNIQUE KEY uk_fact_record_dedupe (import_batch_id, workbook_sheet_option_id, source_row_number, record_sha256),
  KEY idx_fact_batch (import_batch_id),
  KEY idx_fact_sheet (workbook_sheet_option_id),
  KEY idx_fact_odm (odm_id),
  KEY idx_fact_output (output_id),
  KEY idx_fact_section (section_id),
  KEY idx_fact_status (status_id),
  CONSTRAINT fk_fact_batch
    FOREIGN KEY (import_batch_id) REFERENCES import_batch(id)
    ON DELETE CASCADE,
  CONSTRAINT fk_fact_sheet
    FOREIGN KEY (workbook_sheet_option_id) REFERENCES workbook_sheet_option(id)
    ON DELETE CASCADE,
  CONSTRAINT fk_fact_staging
    FOREIGN KEY (staging_row_id) REFERENCES stg_workbook_row(id)
    ON DELETE SET NULL,
  CONSTRAINT fk_fact_odm
    FOREIGN KEY (odm_id) REFERENCES dim_odm(id),
  CONSTRAINT fk_fact_output
    FOREIGN KEY (output_id) REFERENCES dim_output(id),
  CONSTRAINT fk_fact_section
    FOREIGN KEY (section_id) REFERENCES dim_section(id),
  CONSTRAINT fk_fact_status
    FOREIGN KEY (status_id) REFERENCES dim_status(id)
) ENGINE=InnoDB;

INSERT IGNORE INTO dim_status (status_name, status_bucket)
VALUES
  ('Completed', 'completed'),
  ('In Progress', 'in_progress'),
  ('At Risk', 'at_risk'),
  ('Planned', 'planned');

-- -----------------------------------------------------------------------------
-- 3) Ensure workbook_sheet_option rows exist for each legacy workplan_record sheet
-- -----------------------------------------------------------------------------
INSERT INTO workbook_sheet_option (
  import_batch_id,
  sheet_name,
  display_name,
  is_recommended,
  is_selected,
  sheet_position,
  created_at,
  updated_at
)
SELECT
  wr.import_batch_id,
  wr.sheet_name,
  wr.sheet_name,
  0,
  1,
  0,
  CURRENT_TIMESTAMP,
  CURRENT_TIMESTAMP
FROM workplan_record wr
LEFT JOIN workbook_sheet_option wso
  ON wso.import_batch_id = wr.import_batch_id
 AND wso.sheet_name = wr.sheet_name
WHERE wso.id IS NULL
GROUP BY wr.import_batch_id, wr.sheet_name;

-- -----------------------------------------------------------------------------
-- 4) Backfill stg_workbook_row from legacy workplan_record
-- -----------------------------------------------------------------------------
INSERT INTO stg_workbook_row (
  import_batch_id,
  workbook_sheet_option_id,
  source_row_number,
  raw_row_json,
  raw_row_sha256,
  created_at
)
SELECT
  wr.import_batch_id,
  wso.id AS workbook_sheet_option_id,
  COALESCE(wr.source_row_number, wr.id) AS source_row_number,
  JSON_OBJECT(
    'odm', wr.odm,
    'activity', wr.activity,
    'output', wr.output,
    'status', wr.status,
    'progress_notes', wr.progress_notes,
    'planned', wr.planned,
    'actual', wr.actual,
    'timeline', wr.timeline,
    'section', wr.section,
    'sheet_name', wr.sheet_name,
    'source_row_number', COALESCE(wr.source_row_number, wr.id)
  ) AS raw_row_json,
  LOWER(SHA2(
    CONCAT_WS(
      '|',
      wr.import_batch_id,
      wso.id,
      COALESCE(wr.source_row_number, wr.id),
      COALESCE(wr.odm, ''),
      COALESCE(wr.activity, ''),
      COALESCE(wr.output, ''),
      COALESCE(wr.status, ''),
      COALESCE(wr.progress_notes, ''),
      COALESCE(wr.planned, ''),
      COALESCE(wr.actual, ''),
      COALESCE(wr.timeline, ''),
      COALESCE(wr.section, '')
    ),
    256
  )) AS raw_row_sha256,
  CURRENT_TIMESTAMP
FROM workplan_record wr
JOIN workbook_sheet_option wso
  ON wso.import_batch_id = wr.import_batch_id
 AND wso.sheet_name = wr.sheet_name
ON DUPLICATE KEY UPDATE
  raw_row_json = VALUES(raw_row_json);

-- -----------------------------------------------------------------------------
-- 5) Backfill dimensions from legacy rows
-- -----------------------------------------------------------------------------
INSERT INTO dim_odm (odm_name, odm_slug)
SELECT DISTINCT
  TRIM(wr.odm) AS odm_name,
  LOWER(REPLACE(TRIM(wr.odm), ' ', '-')) AS odm_slug
FROM workplan_record wr
WHERE TRIM(COALESCE(wr.odm, '')) <> ''
ON DUPLICATE KEY UPDATE
  odm_slug = VALUES(odm_slug),
  updated_at = CURRENT_TIMESTAMP;

INSERT INTO dim_output (output_name, output_slug)
SELECT DISTINCT
  TRIM(wr.output) AS output_name,
  LOWER(REPLACE(TRIM(wr.output), ' ', '-')) AS output_slug
FROM workplan_record wr
WHERE TRIM(COALESCE(wr.output, '')) <> ''
ON DUPLICATE KEY UPDATE
  output_slug = VALUES(output_slug),
  updated_at = CURRENT_TIMESTAMP;

INSERT INTO dim_section (section_name, section_slug)
SELECT DISTINCT
  TRIM(wr.section) AS section_name,
  LOWER(REPLACE(TRIM(wr.section), ' ', '-')) AS section_slug
FROM workplan_record wr
WHERE TRIM(COALESCE(wr.section, '')) <> ''
ON DUPLICATE KEY UPDATE
  section_slug = VALUES(section_slug),
  updated_at = CURRENT_TIMESTAMP;

INSERT INTO dim_status (status_name, status_bucket)
SELECT DISTINCT
  TRIM(wr.status) AS status_name,
  COALESCE(
    wr.status_bucket,
    CASE
      WHEN LOWER(TRIM(wr.status)) REGEXP 'complete|done|finished|100%' THEN 'completed'
      WHEN LOWER(TRIM(wr.status)) REGEXP 'progress|ongoing|started' THEN 'in_progress'
      WHEN LOWER(TRIM(wr.status)) REGEXP 'risk|delay|pending|late|postpone' THEN 'at_risk'
      ELSE 'planned'
    END
  ) AS status_bucket
FROM workplan_record wr
WHERE TRIM(COALESCE(wr.status, '')) <> ''
ON DUPLICATE KEY UPDATE
  status_bucket = VALUES(status_bucket),
  updated_at = CURRENT_TIMESTAMP;

-- -----------------------------------------------------------------------------
-- 6) Backfill fact table from legacy workplan_record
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
  record_sha256,
  created_at,
  updated_at
)
SELECT
  wr.import_batch_id,
  wso.id AS workbook_sheet_option_id,
  srow.id AS staging_row_id,
  COALESCE(wr.source_row_number, wr.id) AS source_row_number,
  d_odm.id AS odm_id,
  d_output.id AS output_id,
  d_section.id AS section_id,
  d_status.id AS status_id,
  wr.activity,
  wr.progress_notes,
  wr.planned,
  wr.actual,
  wr.timeline,
  JSON_OBJECT(
    'odm', wr.odm,
    'activity', wr.activity,
    'output', wr.output,
    'status', wr.status,
    'progress_notes', wr.progress_notes,
    'planned', wr.planned,
    'actual', wr.actual,
    'timeline', wr.timeline,
    'section', wr.section,
    'sheet_name', wr.sheet_name,
    'status_bucket', wr.status_bucket
  ) AS source_payload_json,
  LOWER(SHA2(
    CONCAT_WS(
      '|',
      wr.import_batch_id,
      wso.id,
      COALESCE(wr.source_row_number, wr.id),
      COALESCE(wr.odm, ''),
      COALESCE(wr.output, ''),
      COALESCE(wr.section, ''),
      COALESCE(wr.status, ''),
      COALESCE(wr.activity, ''),
      COALESCE(wr.progress_notes, ''),
      COALESCE(wr.planned, ''),
      COALESCE(wr.actual, ''),
      COALESCE(wr.timeline, '')
    ),
    256
  )) AS record_sha256,
  CURRENT_TIMESTAMP,
  CURRENT_TIMESTAMP
FROM workplan_record wr
JOIN workbook_sheet_option wso
  ON wso.import_batch_id = wr.import_batch_id
 AND wso.sheet_name = wr.sheet_name
JOIN dim_odm d_odm
  ON d_odm.odm_name = TRIM(wr.odm)
JOIN dim_output d_output
  ON d_output.output_name = TRIM(wr.output)
JOIN dim_section d_section
  ON d_section.section_name = TRIM(wr.section)
JOIN dim_status d_status
  ON d_status.status_name = TRIM(wr.status)
LEFT JOIN stg_workbook_row srow
  ON srow.import_batch_id = wr.import_batch_id
 AND srow.workbook_sheet_option_id = wso.id
 AND srow.source_row_number = COALESCE(wr.source_row_number, wr.id)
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
-- 7) Batch counters/status refresh
-- -----------------------------------------------------------------------------
UPDATE import_batch b
LEFT JOIN (
  SELECT import_batch_id, COUNT(*) AS cnt
  FROM fact_workplan_record
  GROUP BY import_batch_id
) x ON x.import_batch_id = b.id
SET b.records_detected = COALESCE(x.cnt, 0),
    b.etl_status = CASE WHEN COALESCE(x.cnt, 0) > 0 THEN 'loaded' ELSE b.etl_status END,
    b.started_at = COALESCE(b.started_at, b.created_at),
    b.completed_at = CASE WHEN COALESCE(x.cnt, 0) > 0 THEN CURRENT_TIMESTAMP ELSE b.completed_at END,
    b.updated_at = CURRENT_TIMESTAMP;

COMMIT;

-- -----------------------------------------------------------------------------
-- 8) Recreate/ensure normalized summary view
-- -----------------------------------------------------------------------------
CREATE OR REPLACE VIEW v_import_summary AS
SELECT
  f.import_batch_id,
  COUNT(*) AS total_activities,
  SUM(CASE WHEN s.status_bucket = 'completed' THEN 1 ELSE 0 END) AS completed,
  SUM(CASE WHEN s.status_bucket = 'in_progress' THEN 1 ELSE 0 END) AS in_progress,
  SUM(CASE WHEN s.status_bucket = 'at_risk' THEN 1 ELSE 0 END) AS at_risk,
  SUM(CASE WHEN s.status_bucket = 'planned' THEN 1 ELSE 0 END) AS planned
FROM fact_workplan_record f
JOIN dim_status s ON s.id = f.status_id
GROUP BY f.import_batch_id;
