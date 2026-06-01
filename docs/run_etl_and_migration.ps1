[CmdletBinding()]
param(
    [Parameter()]
    [ValidateSet('dev', 'prod')]
    [string]$Mode = 'dev',

    [Parameter()]
    [string]$MySqlExe = 'mysql',

    [Parameter()]
    [string]$Host = '127.0.0.1',

    [Parameter()]
    [int]$Port = 3306,

    [Parameter()]
    [string]$User = 'root',

    [Parameter()]
    [string]$Password,

    [Parameter()]
    [string]$Database = 'monthly_progress_report',

    [Parameter()]
    [switch]$SkipEtl,

    [Parameter()]
    [switch]$NoBackup,

    [Parameter()]
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Write-Step {
    param([string]$Message)
    Write-Host "`n==> $Message" -ForegroundColor Cyan
}

function Get-RepoRoot {
    $scriptDir = Split-Path -Parent $PSCommandPath
    return (Resolve-Path (Join-Path $scriptDir '..')).Path
}

function Get-MySqlBaseArgs {
    param([bool]$UseDatabase = $false)

    $args = @(
        "--host=$Host",
        "--port=$Port",
        "--user=$User",
        '--protocol=TCP',
        '--default-character-set=utf8mb4',
        '--batch',
        '--raw',
        '--silent'
    )

    if ($UseDatabase) {
        $args += "--database=$Database"
    }

    return $args
}

function Invoke-MySqlQuery {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Sql,
        [Parameter()]
        [bool]$UseDatabase = $false
    )

    if ($WhatIf) {
        Write-Host "[WhatIf] mysql -e $Sql" -ForegroundColor Yellow
        return ''
    }

    $baseArgs = Get-MySqlBaseArgs -UseDatabase:$UseDatabase
    $cmdArgs = @() + $baseArgs + @('-e', $Sql)

    $oldPwd = $env:MYSQL_PWD
    try {
        if ($PSBoundParameters.ContainsKey('Password') -and $Password) {
            $env:MYSQL_PWD = $Password
        }

        $output = & $MySqlExe @cmdArgs 2>&1
        if ($LASTEXITCODE -ne 0) {
            throw "MySQL query failed. SQL: $Sql`nOutput: $output"
        }

        if ($null -eq $output) {
            return ''
        }

        return ($output | Out-String).Trim()
    }
    finally {
        if ($PSBoundParameters.ContainsKey('Password') -and $Password) {
            if ($null -ne $oldPwd) {
                $env:MYSQL_PWD = $oldPwd
            }
            else {
                Remove-Item Env:MYSQL_PWD -ErrorAction SilentlyContinue
            }
        }
    }
}

function Invoke-MySqlScriptFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath,
        [Parameter()]
        [bool]$UseDatabase = $false
    )

    if (-not (Test-Path -LiteralPath $FilePath)) {
        throw "Required SQL file not found: $FilePath"
    }

    $resolved = (Resolve-Path -LiteralPath $FilePath).Path.Replace('\', '/')

    if ($WhatIf) {
        Write-Host "[WhatIf] SOURCE $resolved" -ForegroundColor Yellow
        return
    }

    $baseArgs = Get-MySqlBaseArgs -UseDatabase:$UseDatabase
    $sourceSql = "SOURCE $resolved;"
    $cmdArgs = @() + $baseArgs + @('-e', $sourceSql)

    $oldPwd = $env:MYSQL_PWD
    try {
        if ($PSBoundParameters.ContainsKey('Password') -and $Password) {
            $env:MYSQL_PWD = $Password
        }

        $output = & $MySqlExe @cmdArgs 2>&1
        if ($LASTEXITCODE -ne 0) {
            throw "Failed running SQL script: $FilePath`nOutput: $output"
        }
    }
    finally {
        if ($PSBoundParameters.ContainsKey('Password') -and $Password) {
            if ($null -ne $oldPwd) {
                $env:MYSQL_PWD = $oldPwd
            }
            else {
                Remove-Item Env:MYSQL_PWD -ErrorAction SilentlyContinue
            }
        }
    }
}

$repoRoot = Get-RepoRoot
$sqlSchema = Join-Path $repoRoot 'docs\mysql_schema.sql'
$sqlMigrate = Join-Path $repoRoot 'docs\migrate_flat_to_normalized.sql'
$sqlEtl = Join-Path $repoRoot 'docs\etl_upsert.sql'

$lockName = 'monthly_progress_report_rollout_lock'
$lockAcquired = $false

Write-Step "Starting ETL/migration runner (mode: $Mode)"
Write-Host "Repo root: $repoRoot"
Write-Host "MySQL target: $User@$Host`:$Port / DB=$Database"

if (-not (Get-Command $MySqlExe -ErrorAction SilentlyContinue)) {
    throw "MySQL client executable not found: $MySqlExe"
}

try {
    Write-Step 'Precheck'
    $pre = Invoke-MySqlQuery -Sql "SELECT NOW() AS run_started_at, VERSION() AS mysql_version;" -UseDatabase:$false
    Write-Host $pre

    if ($Mode -eq 'prod') {
        Write-Step 'Acquiring rollout lock'
        $lockResult = Invoke-MySqlQuery -Sql "SELECT GET_LOCK('$lockName', 60) AS lock_acquired;" -UseDatabase:$false
        Write-Host $lockResult

        if ($lockResult -notmatch '1') {
            throw "Could not acquire lock '$lockName'. Another rollout might be in progress."
        }

        $lockAcquired = $true

        if (-not $NoBackup) {
            Write-Step 'Creating production backup snapshots of legacy tables'
            $ts = Get-Date -Format 'yyyyMMdd_HHmmss'

            Invoke-MySqlQuery -UseDatabase:$true -Sql "CREATE TABLE IF NOT EXISTS backup_import_batch_$ts AS SELECT * FROM import_batch;"
            Invoke-MySqlQuery -UseDatabase:$true -Sql "CREATE TABLE IF NOT EXISTS backup_workbook_sheet_option_$ts AS SELECT * FROM workbook_sheet_option;"
            Invoke-MySqlQuery -UseDatabase:$true -Sql "CREATE TABLE IF NOT EXISTS backup_workplan_record_$ts AS SELECT * FROM workplan_record;"

            Write-Host "Backup tables created with suffix: $ts"
        }
        else {
            Write-Host 'Skipping backups due to -NoBackup switch' -ForegroundColor Yellow
        }
    }

    Write-Step 'Applying normalized schema baseline'
    Invoke-MySqlScriptFile -FilePath $sqlSchema -UseDatabase:$false

    Write-Step 'Running flat-to-normalized migration'
    Invoke-MySqlScriptFile -FilePath $sqlMigrate -UseDatabase:$true

    if (-not $SkipEtl) {
        Write-Step 'Running ETL upsert stage'
        Invoke-MySqlScriptFile -FilePath $sqlEtl -UseDatabase:$true
    }
    else {
        Write-Host 'Skipping ETL upsert due to -SkipEtl switch' -ForegroundColor Yellow
    }

    Write-Step 'Post-run validation: object existence'
    $objects = Invoke-MySqlQuery -UseDatabase:$true -Sql @"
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
"@
    Write-Host $objects

    Write-Step 'Post-run validation: row counts'
    $counts = Invoke-MySqlQuery -UseDatabase:$true -Sql @"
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
"@
    Write-Host $counts

    Write-Step 'Post-run validation: summary sample'
    $summary = Invoke-MySqlQuery -UseDatabase:$true -Sql "SELECT * FROM v_import_summary ORDER BY import_batch_id DESC LIMIT 20;"
    Write-Host $summary

    Write-Step 'Completed successfully'
}
finally {
    if ($Mode -eq 'prod' -and $lockAcquired) {
        Write-Step 'Releasing rollout lock'
        try {
            $unlock = Invoke-MySqlQuery -Sql "SELECT RELEASE_LOCK('$lockName') AS lock_released;" -UseDatabase:$false
            Write-Host $unlock
        }
        catch {
            Write-Warning "Failed to release lock '$lockName': $($_.Exception.Message)"
        }
    }
}
