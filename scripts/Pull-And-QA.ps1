<#
  Pull-And-QA.ps1 -- desktop side. Downloads the newest `qa-latest` build from GitHub, deploys it,
  runs the live QA against real OneNote, and posts the report into the release notes so the cloud
  session can read it. No building here, no manual copying.

    pwsh scripts\Pull-And-QA.ps1            # once
    pwsh scripts\Pull-And-QA.ps1 -Watch     # leave running: polls every 60 s, tests each new build

  Needs: gh (logged in: `gh auth login`), Python 3, scripts\qa\qa.config.json.
  Quits any running OneNoteMcp.exe to release the file lock; Claude Desktop restarts it on next use.
#>
param(
  [string]$Repo = 'Balzarotti-Lab/onenote-mcp',
  [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'onenote-mcp'),
  [switch]$Watch,
  [string]$Only = ''
)
$ErrorActionPreference = 'Stop'
Set-Location (Split-Path $PSScriptRoot -Parent)
$marker = Join-Path $InstallDir '.last-sha'

function Run-Once {
  $rel = gh api "repos/$Repo/releases/tags/qa-latest" | ConvertFrom-Json
  if ($rel.body -notmatch 'sha: (\w+)') { return $false }
  $sha = $Matches[1]
  if ((Test-Path $marker) -and ((Get-Content $marker) -eq $sha) -and $rel.body -match 'status: tested') { return $false }
  Write-Host "New build $sha -> deploying and testing"
  $tmp = Join-Path $env:TEMP "qa-dl-$sha"
  Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
  gh release download qa-latest --repo $Repo --pattern '*.zip' --dir $tmp --clobber
  Get-Process OneNoteMcp -ErrorAction SilentlyContinue | Stop-Process -Force
  New-Item -ItemType Directory -Force $InstallDir | Out-Null
  Expand-Archive (Get-ChildItem $tmp -Filter *.zip | Select-Object -First 1).FullName $InstallDir -Force
  $qa = @('scripts\qa\live_qa.py', '--exe', (Join-Path $InstallDir 'OneNoteMcp.exe'), '--expect-sha', $sha, '--out', 'qa-reports')
  if ($Only) { $qa += @('--only', $Only) }
  python @qa
  $code = $LASTEXITCODE
  $report = Get-ChildItem qa-reports -Filter 'live-qa-*.md' | Sort-Object LastWriteTime | Select-Object -Last 1
  $notes = "sha: $sha`nstatus: tested (exit $code)`n`n" + (Get-Content $report.FullName -Raw)
  $nf = Join-Path $tmp 'notes.md'; Set-Content $nf $notes -Encoding utf8
  gh release edit qa-latest --repo $Repo --notes-file $nf | Out-Null
  Set-Content $marker $sha
  Write-Host "Report posted to release notes (exit $code)"
  return $true
}

if ($Watch) { while ($true) { try { [void](Run-Once) } catch { Write-Warning $_ }; Start-Sleep 60 } }
else { [void](Run-Once) }
