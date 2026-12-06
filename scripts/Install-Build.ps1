<#
  Install-Build.ps1 -- replace the deployed pp-onenote exe with a downloaded build zip, then (optionally) run live QA.
    pwsh scripts\Install-Build.ps1                      # newest OneNoteMcp-*.zip in Downloads
    pwsh scripts\Install-Build.ps1 -Zip C:\path\x.zip -RunQA
  By default installs into a TEST folder, %LOCALAPPDATA%\onenote-mcp-test, so the exe Claude Desktop is running is NOT
  touched and Desktop needs no restart. Add -Promote to ALSO replace Desktop's copy (%LOCALAPPDATA%\onenote-mcp; the old
  one is kept in <dir>.prev); that stops Desktop's running server, so restart Desktop afterwards.
#>
param(
  [string]$Zip,
  [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'onenote-mcp-test'),
  [string]$DesktopDir = (Join-Path $env:LOCALAPPDATA 'onenote-mcp'),
  [switch]$Promote,
  [switch]$RunQA
)
$ErrorActionPreference = 'Stop'
if (-not $Zip) {
  $Zip = (Get-ChildItem (Join-Path $env:USERPROFILE 'Downloads') -Filter 'OneNoteMcp-*.zip' |
          Sort-Object LastWriteTime | Select-Object -Last 1).FullName
}
if (-not $Zip -or -not (Test-Path $Zip)) { throw 'No OneNoteMcp-*.zip found; pass -Zip' }
function Install-To($dir) {
  Write-Host "Installing $Zip -> $dir"
  # Only stop servers running from THIS folder (never other copies, e.g. Desktop's, unless it is the target).
  Get-Process OneNoteMcp -ErrorAction SilentlyContinue |
    Where-Object { $_.Path -and ($_.Path -like (Join-Path $dir '*')) } | Stop-Process -Force
  $prev = "$dir.prev"
  if (Test-Path $dir) { Remove-Item -Recurse -Force $prev -ErrorAction SilentlyContinue; Move-Item $dir $prev }
  Expand-Archive $Zip $dir -Force
  if (-not (Test-Path (Join-Path $dir 'OneNoteMcp.exe'))) { throw "OneNoteMcp.exe missing after unzip; previous version is in $prev" }
}
Install-To $InstallDir
$exe = Join-Path $InstallDir 'OneNoteMcp.exe'
if ($Promote) {
  Install-To $DesktopDir
  Write-Host 'Promoted to the Claude Desktop folder. Fully restart Claude Desktop so it reloads the tools.'
} else {
  Write-Host 'Installed to the test folder only; Claude Desktop was not touched.'
}
if ($RunQA) {
  Set-Location (Split-Path $PSScriptRoot -Parent)
  python scripts\qa\live_qa.py --exe $exe
  exit $LASTEXITCODE
}
