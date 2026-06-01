-- =============================================================================
-- RUNBOOK ORCHESTRATOR: ETL + MIGRATION (DEV / PROD)
-- File: docs/run_etl_and_migration.sql
-- Target: MySQL 8.0+ (run from mysql client)
-- =============================================================================
--
-- PURPOSE
--   Single-run order-of-operations guide for:
--     1) Schema bootstrap/upgrade (normalized design)
--     2) Flat -> normalized migration
--     3) ETL upsert execution (optional per rollout mode)
--
-- IMPORTANT
--   - Run from repository root so relative paths resolve.
--   - Execute EXACTLY one path below: DEV or PROD.
--
-- EXAMPLE EXECUTION
--   mysql -u <user> -p < docs/run_etl_and_migration.sql
--
-- =============================================================================

-- -----------------------------------------------------------------------------
-- 0) PRECHECK QUERIES (run first)
-- -----------------------------------------------------------------------------
SELECT 'PRECHECK: starting orchestrator' AS step;
SELECT NOW() AS run_started_at, VERSION() AS mysql_version;
SELECT DATABASE() AS current_database;

-- -----------------------------------------------------------------------------
-- 1) DEV ROLLOUT (exact sequence)
-- -----------------------------------------------------------------------------
-- Execute these commands in order from mysql client:
--
--   SOURCE docs/mysql_schema.sql;
--   SOURCE docs/migrate_flat_to_normalized.sql;
--   SOURCE docs/etl_upsert.sql;
--
-- Use DEV when you want fast iteration and no backup table snapshotting.

-- -----------------------------------------------------------------------------
-- 2) PROD ROLLOUT (exact sequence)
-- -----------------------------------------------------------------------------
-- Step A: acquire lock
SELECT GET_LOCK('monthly_progress_report_rollout_lock', 60) AS lock_acquired;

-- Step B: create safety snapshots (timestamp suffix)
SET @ts = DATE_FORMAT(NOW(), '%Y%m%d_%H%i%S');

SET @q1 = CONCAT('CREATE TABLE IF NOT EXISTS backup_import_batch_', @ts, ' AS SELECT * FROM import_batch');
PREPARE s1 FROM @q1; EXECUTE s1; DEALLOCATE PREPARE s1;

SET @q2 = CONCAT('CREATE TABLE IF NOT EXISTS backup_workbook_sheet_option_', @ts, ' AS SELECT * FROM workbook_sheet_option');
PREPARE s2 FROM @q2; EXECUTE s2; DEALLOCATE PREPARE s2;

SET @q3 = CONCAT('CREATE TABLE IF NOT EXISTS backup_workplan_record_', @ts, ' AS SELECT * FROM workplan_record');
PREPARE s3 FROM @q3; EXECUTE s3; DEALLOCATE PREPARE s3;

-- Step C: run core rollout scripts in order from mysql client:
--
--   SOURCE docs/mysql_schema.sql;
--   SOURCE docs/migrate_flat_to_normalized.sql;
--   SOURCE docs/etl_upsert.sql;
--
-- If parser staging is empty, skip the etl_upsert.sql step.

-- Step D: release lock after successful rollout
SELECT RELEASE_LOCK('monthly_progress_report_rollout_lock') AS lock_released;

-- -----------------------------------------------------------------------------
-- 3) POST-RUN VALIDATION (run in both DEV and PROD)
-- -----------------------------------------------------------------------------
SELECT 'POSTCHECK: object existence' AS step;
SELECT TABLE_NAME
FROM information_schema.tables
WHERE table_schema = DATABASE()
  AND table_name IN (
    'import_batch',
    'workbook_sheet_option',
    'stg_workbook_row',
    'dim_odm',
    'dim_output',
    'dim_section',
    'dim_status',
    'fact_workplan_record'
  )
ORDER BY table_name;

SELECT 'POSTCHECK: row counts' AS step;
SELECT 'import_batch' AS table_name, COUNT(*) AS row_count FROM import_batch
UNION ALL
SELECT 'workbook_sheet_option', COUNT(*) FROM workbook_sheet_option
UNION ALL
SELECT 'stg_workbook_row', COUNT(*) FROM stg_workbook_row
UNION ALL
SELECT 'dim_odm', COUNT(*) FROM dim_odm
UNION ALL
SELECT 'dim_output', COUNT(*) FROM dim_output
UNION ALL
SELECT 'dim_section', COUNT(*) FROM dim_section
UNION ALL
SELECT 'dim_status', COUNT(*) FROM dim_status
UNION ALL
SELECT 'fact_workplan_record', COUNT(*) FROM fact_workplan_record;

SELECT 'POSTCHECK: summary view sample' AS step;
SELECT * FROM v_import_summary ORDER BY import_batch_id DESC LIMIT 20;

SELECT 'DONE: rollout orchestrator completed' AS status, NOW() AS run_finished_at;
