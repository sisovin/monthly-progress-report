param(
    [int]$Port = 5000,
    [switch]$Public = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-WorkspaceRoot {
    return (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
}

function Find-TunnelCommand {
    $workspaceRoot = Get-WorkspaceRoot
    $localDevtunnel = Join-Path $workspaceRoot 'tools\devtunnel.exe'
    if (Test-Path $localDevtunnel) {
        return $localDevtunnel
    }

    foreach ($name in @('asse', 'devtunnel')) {
        $command = Get-Command $name -ErrorAction SilentlyContinue
        if ($command) {
            return $command.Source
        }
    }

    return $null
}

function Test-LocalServer {
    param([int]$Port)

    try {
        $response = Invoke-RestMethod -Uri "http://127.0.0.1:$Port/healthz" -TimeoutSec 5
        return $response.status -eq 'ok'
    }
    catch {
        return $false
    }
}

if (-not (Test-LocalServer -Port $Port)) {
    Write-Error "Local app is not healthy on http://127.0.0.1:$Port/healthz. Start the server first, then retry."
}

$tunnelCommand = Find-TunnelCommand
if (-not $tunnelCommand) {
    Write-Host "No supported tunnel CLI found in PATH." -ForegroundColor Yellow
    Write-Host "Expected one of:" -ForegroundColor Yellow
    Write-Host "  - asse" -ForegroundColor Yellow
    Write-Host "  - devtunnel" -ForegroundColor Yellow
    Write-Host "" 
    Write-Host "After installing a tunnel CLI, rerun:" -ForegroundColor Cyan
    Write-Host "  .\scripts\start-tunnel.ps1 -Port $Port" -ForegroundColor Cyan
    exit 1
}

if ([System.IO.Path]::GetFileNameWithoutExtension($tunnelCommand) -eq 'asse') {
    if ($Public) {
        & $tunnelCommand dev tunnel --port $Port --public
    }
    else {
        & $tunnelCommand dev tunnel --port $Port
    }
    exit $LASTEXITCODE
}

if ([System.IO.Path]::GetFileNameWithoutExtension($tunnelCommand) -eq 'devtunnel') {
    $arguments = @('host', '-p', $Port)
    if ($Public) {
        $arguments += '--allow-anonymous'
    }

    & $tunnelCommand @arguments
    exit $LASTEXITCODE
}
