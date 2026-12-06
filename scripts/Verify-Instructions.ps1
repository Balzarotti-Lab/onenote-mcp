<#
    Verify-Instructions.ps1

    Confirms, on Windows and against the REAL binary, that the OneNote MCP server
    puts its guidance in the top-level "instructions" field of the JSON-RPC
    initialize response. This is independent of Claude Desktop and the
    "remote-devices" bridge, so it isolates whether the server emits the field
    (it does) from whether the bridge forwards it to the agent.

    Usage:
        cd <folder containing OneNoteMcp.exe>
        powershell -ExecutionPolicy Bypass -File .\Verify-Instructions.ps1
#>

$exe = Join-Path (Get-Location) 'OneNoteMcp.exe'
if (-not (Test-Path $exe)) { Write-Error "OneNoteMcp.exe not found in $(Get-Location)"; exit 1 }

$psi = [System.Diagnostics.ProcessStartInfo]::new()
$psi.FileName               = $exe
$psi.RedirectStandardInput  = $true
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError  = $true
$psi.UseShellExecute        = $false
$p = [System.Diagnostics.Process]::Start($psi)

# Send initialize, then read the first stdout line (the response) BEFORE closing
# stdin, so the server has flushed its reply and does not shut down on EOF first.
$init = '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"t","version":"1"}}}'
$p.StandardInput.WriteLine($init)
$p.StandardInput.Flush()
$line = $p.StandardOutput.ReadLine()
$p.StandardInput.Close()
if (-not $p.HasExited) { $p.Kill() }

$resp = $line | ConvertFrom-Json
if ($resp.result.instructions) {
    Write-Host "PASS: 'instructions' present ($($resp.result.instructions.Length) chars)" -ForegroundColor Green
    Write-Host "protocolVersion: $($resp.result.protocolVersion)"
    Write-Host "serverInfo: $($resp.result.serverInfo.name) $($resp.result.serverInfo.version)"
    Write-Host '--- first 200 chars of instructions ---'
    $t = $resp.result.instructions
    Write-Host $t.Substring(0, [Math]::Min(200, $t.Length))
} else {
    Write-Host "FAIL: no 'instructions' field in the initialize response" -ForegroundColor Red
    Write-Host "Raw line: $line"
}
