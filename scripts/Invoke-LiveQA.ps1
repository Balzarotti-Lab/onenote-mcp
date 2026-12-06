<#
  Invoke-LiveQA.ps1 -- one command: (build + COM-free tests) -> publish -> deploy -> live QA against real OneNote.
  Run from the repo root on the Windows machine with OneNote desktop.

    pwsh scripts\Invoke-LiveQA.ps1                 # full cycle
    pwsh scripts\Invoke-LiveQA.ps1 -SkipPublish    # re-run QA against the deployed exe
    pwsh scripts\Invoke-LiveQA.ps1 -Only d7,ink    # subset of scenarios

  Deploys to $env:LOCALAPPDATA\onenote-mcp (stable path, outside the repo; override with -InstallDir).
  Close Claude Desktop first if it is running the deployed exe (the exe is locked while running).
#>
param(
  [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'onenote-mcp'),
  [switch]$SkipTests,
  [switch]$SkipPublish,
  [string]$Only = ''
)
$ErrorActionPreference = 'Stop'
Set-Location (Split-Path $PSScriptRoot -Parent)

if (-not $SkipPublish) {
  if (-not $SkipTests) {
    dotnet test OneNoteMcp.sln --filter "FullyQualifiedName~ImageProcessing|FullyQualifiedName~HierarchyParser|FullyQualifiedName~ServerScaffold|FullyQualifiedName~ServerInstructions|FullyQualifiedName~ServerInitialize|FullyQualifiedName~ImageHandle|FullyQualifiedName~RenderTools|FullyQualifiedName~CompactPageParser"
    if ($LASTEXITCODE) { throw 'COM-free unit tests failed' }
  }
  # Warn (don't auto-commit): the hash embedded in the build should match a commit.
  if (git status --porcelain -- src) { Write-Warning 'Uncommitted changes under src\: the embedded git hash will not match the code.' }
  Remove-Item -Recurse -Force src\OneNoteMcp\obj\Release, src\OneNoteMcp\bin\Release -ErrorAction SilentlyContinue
  Get-Process OneNoteMcp -ErrorAction SilentlyContinue | Stop-Process -Force   # release exe lock
  dotnet publish src\OneNoteMcp\OneNoteMcp.csproj -c Release -r win-x64 --self-contained true -o out\onenote-mcp
  if ($LASTEXITCODE) { throw 'publish failed' }
  New-Item -ItemType Directory -Force $InstallDir | Out-Null
  Copy-Item out\onenote-mcp\* $InstallDir -Recurse -Force
}

$sha = (git rev-parse --short=7 HEAD).Trim()
$qaArgs = @('scripts\qa\live_qa.py', '--exe', (Join-Path $InstallDir 'OneNoteMcp.exe'), '--expect-sha', $sha)
if ($Only) { $qaArgs += @('--only', $Only) }
python @qaArgs
exit $LASTEXITCODE
