param(
    [Parameter(Mandatory=$true)][string]$ServerUrl,
    [Parameter(Mandatory=$true)][string]$PairingCode,
    [switch]$Headless
)
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
if (-not (Test-Path ".agent_venv\Scripts\python.exe")) {
    python -m venv .agent_venv
}
& ".\.agent_venv\Scripts\pip.exe" install --quiet -r requirements-agent.txt
$argsList = @("excelflow_agent.py", "--server", $ServerUrl, "--pair", $PairingCode)
if ($Headless) { $argsList += "--headless" }
& ".\.agent_venv\Scripts\python.exe" @argsList
