param(
    [int]$Port = 5000
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-WorkspaceRoot {
    return (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
}

function Get-ToolStatus {
    param([string]$Name)

    if ($Name -eq 'devtunnel') {
        $workspaceRoot = Get-WorkspaceRoot
        $localDevtunnel = Join-Path $workspaceRoot 'tools\devtunnel.exe'
        if (Test-Path $localDevtunnel) {
            return [pscustomobject]@{
                name = $Name
                installed = $true
                path = $localDevtunnel
            }
        }
    }

    $command = Get-Command $Name -ErrorAction SilentlyContinue
    if ($command) {
        return [pscustomobject]@{
            name = $Name
            installed = $true
            path = $command.Source
        }
    }

    return [pscustomobject]@{
        name = $Name
        installed = $false
        path = $null
    }
}

function Get-HealthStatus {
    param([int]$Port)

    try {
        $response = Invoke-RestMethod -Uri "http://127.0.0.1:$Port/healthz" -TimeoutSec 5
        return [pscustomobject]@{
            ok = ($response.status -eq 'ok')
            detail = $response
        }
    }
    catch {
        return [pscustomobject]@{
            ok = $false
            detail = $_.Exception.Message
        }
    }
}

$health = Get-HealthStatus -Port $Port
$asse = Get-ToolStatus -Name 'asse'
$devtunnel = Get-ToolStatus -Name 'devtunnel'

Write-Host 'Tunnel Doctor' -ForegroundColor Cyan
Write-Host '=============' -ForegroundColor Cyan
Write-Host "Local app health: $(if ($health.ok) { 'ok' } else { 'not-ok' })"
Write-Host "Port: $Port"
Write-Host "Health detail: $($health.detail | ConvertTo-Json -Compress)"
Write-Host ""
Write-Host "Tunnel CLI availability:"
Write-Host "- asse: $(if ($asse.installed) { "installed ($($asse.path))" } else { 'missing' })"
Write-Host "- devtunnel: $(if ($devtunnel.installed) { "installed ($($devtunnel.path))" } else { 'missing' })"
Write-Host ""

if (-not $health.ok) {
    Write-Host "Start the FastAPI app first:" -ForegroundColor Yellow
    Write-Host "  .\scripts\start-server.ps1 -Port $Port" -ForegroundColor Yellow
}

if (-not $asse.installed -and -not $devtunnel.installed) {
    Write-Host "No supported tunnel CLI is installed." -ForegroundColor Yellow
    Write-Host "Install one, then run:" -ForegroundColor Yellow
    Write-Host "  .\scripts\start-tunnel.ps1 -Port $Port" -ForegroundColor Yellow
}
elseif ($asse.installed) {
    Write-Host "Recommended tunnel command:" -ForegroundColor Green
    Write-Host "  .\scripts\start-tunnel.ps1 -Port $Port" -ForegroundColor Green
}
else {
    Write-Host "Recommended tunnel command:" -ForegroundColor Green
    Write-Host "  .\scripts\start-tunnel.ps1 -Port $Port" -ForegroundColor Green
    Write-Host "This will use the installed devtunnel CLI with anonymous access." -ForegroundColor Green
}

Write-Host ""
Write-Host "If a public URL returns HTTP 504 while local /healthz is OK, the failure is usually in the tunnel edge, auth policy, or stale tunnel session rather than this app." -ForegroundColor DarkYellow