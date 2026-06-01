[CmdletBinding()]
param(
    [Parameter()]
    [ValidateSet('dev', 'prod')]
    [string]$Mode = 'dev',

    [Parameter()]
    [switch]$SkipEtl,

    [Parameter()]
    [switch]$NoBackup,

    [Parameter()]
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Laragon-friendly defaults
$repoRoot = (Resolve-Path (Join-Path (Split-Path -Parent $PSCommandPath) '..')).Path
$runner = Join-Path $repoRoot 'docs\run_etl_and_migration.ps1'

$mysqlExe = 'mysql'
$hostName = '127.0.0.1'
$port = 3306
$user = 'root'
$database = 'monthly_progress_report'

# Optional env var shortcuts:
#   setx MPR_DB_PASSWORD "your-password"
#   setx MPR_DB_USER "root"
if ($env:MPR_DB_USER) {
    $user = $env:MPR_DB_USER
}

$password = $env:MPR_DB_PASSWORD
if (-not $password) {
    $secure = Read-Host -Prompt "MySQL password for user '$user' (leave blank for none)" -AsSecureString
    $password = [System.Net.NetworkCredential]::new('', $secure).Password
}

$invokeParams = @{
    Mode = $Mode
    MySqlExe = $mysqlExe
    Host = $hostName
    Port = $port
    User = $user
    Database = $database
}

# Pass empty password only if explicitly entered; otherwise omit.
if ($null -ne $password) {
    $invokeParams.Password = $password
}

if ($SkipEtl) { $invokeParams.SkipEtl = $true }
if ($NoBackup) { $invokeParams.NoBackup = $true }
if ($WhatIf) { $invokeParams.WhatIf = $true }

Write-Host "Running ETL/Migration in mode '$Mode' against $user@$hostName`:$port/$database" -ForegroundColor Cyan
& $runner @invokeParams
