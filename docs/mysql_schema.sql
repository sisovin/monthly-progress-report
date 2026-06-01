-- Monthly Progress Report: MySQL schema (normalized + ETL audit-ready)
-- Derived from ReportGenerator.py ingestion model (WorkplanRecord + sheet selection flow)
-- MySQL 8.0+

CREATE DATABASE IF NOT EXISTS monthly_progress_report
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_0900_ai_ci;

USE monthly_progress_report;

SET NAMES utf8mb4;

-- 1) Import batch (one upload/generation execution)
CREATE TABLE IF NOT EXISTS import_batch (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  source_filename VARCHAR(255) NOT NULL,
  source_file_sha256 CHAR(64) NULL,
  preferred_sheet_name VARCHAR(255) NULL,
  selected_sheet_name VARCHAR(255) NOT NULL,
  template_sections_json JSON NULL,
  records_detected INT UNSIGNED NOT NULL DEFAULT 0,

  etl_status ENUM('received', 'parsed', 'loaded', 'failed') NOT NULL DEFAULT 'received',
  etl_version VARCHAR(50) NOT NULL DEFAULT 'v1',
  error_message TEXT NULL,

  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  started_at DATETIME NULL,
  completed_at DATETIME NULL,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (id),
  UNIQUE KEY uk_import_batch_file_hash (source_file_sha256, created_at),
  KEY idx_import_batch_created_at (created_at),
  KEY idx_import_batch_selected_sheet (selected_sheet_name),
  KEY idx_import_batch_etl_status (etl_status)
) ENGINE=InnoDB;

-- 2) Workbook sheet metadata discovered during /api/workbook/sheets
CREATE TABLE IF NOT EXISTS workbook_sheet_option (
  id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
  import_batch_id BIGINT UNSIGNED NOT NULL,
  sheet_name VARCHAR(255) NOT NULL,
  display_name VARCHAR(300) NOT NULL,
  is_recommended TINYINT(1) NOT NULL DEFAULT 0,
  is_selected TINYINT(1) NOT NULL DEFAULT 0,
  sheet_position INT UNSIGNED NOT NULL,

  source_sheet_snapshot_json JSON NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,

  PRIMARY KEY (id),
  UNIQUE KEY uk_batch_sheet (import_batch_id, sheet_name),
  KEY idx_sheet_selected (import_batch_id, is_selected),
  KEY idx_sheet_position (import_batch_id, sheet_position),
  CONSTRAINT fk_sheet_option_batch
    FOREIGN KEY (import_batch_id) REFERENCES import_batch(id)
    ON DELETE CASCADE
) ENGINE=InnoDB;

-- 3) Raw staging rows (audit trail, replay, troubleshooting)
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

-- 4) Normalized dimensions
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
  output_name VARCHAR(700) NOT NULL,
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
  status_name VARCHAR(700) NOT NULL,
  status_bucket ENUM('completed', 'in_progress', 'at_risk', 'planned') NOT NULL,
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (id),
  UNIQUE KEY uk_dim_status_name (status_name),
  KEY idx_dim_status_bucket (status_bucket)
) ENGINE=InnoDB;

-- 5) Canonical normalized fact table (WorkplanRecord)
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

-- Optional: seed common status dictionary
INSERT IGNORE INTO dim_status (status_name, status_bucket)
VALUES
  ('Completed', 'completed'),
  ('In Progress', 'in_progress'),
  ('At Risk', 'at_risk'),
  ('Planned', 'planned');

-- Consolidated summary compatible with API usage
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
