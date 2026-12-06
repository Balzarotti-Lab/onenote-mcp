# Local dev + automated live QA (Windows)

The cloud sandbox has no .NET and no OneNote, so build/test/live-QA run on the Windows machine
with OneNote desktop. Best driver: **Claude Code running locally** (CLI or desktop "Code" tab) in
a clone of this repo, so it can build, run the exe and read the QA report itself.

## One-time setup
1. Install .NET 8 SDK, Git, Python 3.10+, Claude Code (`claude`).
2. `git clone https://github.com/Balzarotti-Lab/onenote-mcp` ; `git checkout feature/structured-read`
   (remote `origin` here is the fork; CLAUDE.md's `origin`/`myfork` naming refers to the old VM clone --
   check `git remote -v` before pushing, never push to PetePeter's repo).
3. `copy scripts\qa\qa.config.example.json scripts\qa\qa.config.json` and edit notebook/section/page names.
4. Install location: `%LOCALAPPDATA%\onenote-mcp` is fine (stable, per-user, no admin). Keep the
   *repo* elsewhere (e.g. `C:\dev\onenote-mcp`); the install dir holds only the published exe.
   Re-point Claude Desktop's `pp-onenote` entry there, or run `python deployToClaude.py`
   to register with Claude Code.

## Every cycle
```powershell
pwsh scripts\Invoke-LiveQA.ps1            # tests -> publish -> deploy -> live QA
pwsh scripts\Invoke-LiveQA.ps1 -SkipPublish -Only d7,ink
```
Reports: `qa-reports\live-qa-<timestamp>.md/.json` (git-ignored). Exit code 1 on any FAIL.
Live QA is read-only; the harness runs on the same machine as the exe, so rendered files are
directly checkable (this sidesteps D12 for testing; D12 itself is still open for remote clients).

## Notes
- Hands-off loop: cloud runs `scripts/publish-build.sh --wait` (cross-builds win-x64, publishes prerelease `qa-latest`); desktop runs `pwsh scripts\Pull-And-QA.ps1 -Watch` (needs `gh auth login`), which deploys, runs live QA and writes the report into the release notes for the cloud to read.
- Release v1.1.0 only contains Stage 1 (`main`). The feature-branch build must be published locally.
- Scenarios cover D7 (vs. raw-XML ground truth), D14, D11/D13 metrics, D15, routing smoke.
  D11/D12/D13/D15 are open issues -- the QA reports them as INFO/WARN, not fixed yet.

## Testing without Claude Desktop
`live_qa.py` launches the exe itself over stdio, so no Desktop is involved. `Install-Build.ps1` installs to
`%LOCALAPPDATA%\onenote-mcp-test` by default (Desktop's running copy is untouched, no restart). Add `-Promote` when you
want Desktop to use the new build too (stops Desktop's server; restart Desktop afterwards).
