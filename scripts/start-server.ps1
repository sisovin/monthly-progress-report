param(
    [int]$Port = 5000
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-WorkspaceRoot {
    return (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
}

function Get-PythonCommand {
    $workspaceRoot = Get-WorkspaceRoot
    $venvPython = Join-Path $workspaceRoot '.venv\Scripts\python.exe'
    if (Test-Path $venvPython) {
        return $venvPython
    }

    $command = Get-Command python -ErrorAction SilentlyContinue
    if ($command) {
        return $command.Source
    }

    throw 'Python was not found. Activate or create the project virtual environment, then retry.'
}

$workspaceRoot = Get-WorkspaceRoot
$pythonCommand = Get-PythonCommand

Push-Location $workspaceRoot
try {
    $env:PORT = "$Port"
    $env:FLASK_HOST = '127.0.0.1'
    $env:FLASK_PORT = "$Port"
    if (-not $env:FLASK_DEBUG) {
        $env:FLASK_DEBUG = '1'
    }

    & $pythonCommand .\main.py
}
finally {
    Pop-Location
}
