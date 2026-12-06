<#
  Install-Build.ps1 -- replace the deployed pp-onenote exe with a downloaded build zip, then (optionally) run live QA.
    pwsh scripts\Install-Build.ps1                      # newest OneNoteMcp-*.zip in Downloads
    pwsh scripts\Install-Build.ps1 -Zip C:\path\x.zip -RunQA
  Default install dir: %LOCALAPPDATA%\onenote-mcp (previous version kept in <dir>.prev). Restart Claude Desktop afterwards.
#>
param(
  [string]$Zip,
  [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'onenote-mcp'),
  [switch]$RunQA
)
$ErrorActionPreference = 'Stop'
if (-not $Zip) {
  $Zip = (Get-ChildItem (Join-Path $env:USERPROFILE 'Downloads') -Filter 'OneNoteMcp-*.zip' |
          Sort-Object LastWriteTime | Select-Object -Last 1).FullName
}
if (-not $Zip -or -not (Test-Path $Zip)) { throw 'No OneNoteMcp-*.zip found; pass -Zip' }
Write-Host "Installing $Zip -> $InstallDir"
Get-Process OneNoteMcp -ErrorAction SilentlyContinue | Stop-Process -Force
$prev = "$InstallDir.prev"
if (Test-Path $InstallDir) { Remove-Item -Recurse -Force $prev -ErrorAction SilentlyContinue; Move-Item $InstallDir $prev }
Expand-Archive $Zip $InstallDir -Force
$exe = Join-Path $InstallDir 'OneNoteMcp.exe'
if (-not (Test-Path $exe)) { throw "OneNoteMcp.exe missing after unzip; previous version is in $prev" }
Write-Host 'Installed. Fully restart Claude Desktop so it reloads the tools.'
if ($RunQA) {
  Set-Location (Split-Path $PSScriptRoot -Parent)
  python scripts\qa\live_qa.py --exe $exe
  exit $LASTEXITCODE
}
