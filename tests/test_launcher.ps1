$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$LauncherPath = Join-Path $Root "launch-md-slide-tool.ps1"
$Source = Get-Content -LiteralPath $LauncherPath -Raw
$Tokens = $null
$ParseErrors = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseInput($Source, [ref]$Tokens, [ref]$ParseErrors)
if ($ParseErrors.Count) {
    $ParseErrors | Format-List | Out-String | Write-Error
}
$Function = $Ast.Find({
    param($Node)
    $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq "Test-McpInitializeResponse"
}, $true)
if (-not $Function) { throw "Test-McpInitializeResponse was not found in the launcher." }
Invoke-Expression $Function.Extent.Text

$MatchingJson = '{"jsonrpc":"2.0","id":1,"result":{"serverInfo":{"name":"md-slide-tool","version":"1.0"}}}'
$MatchingSse = "event: message`ndata: $MatchingJson`n`n"
$OtherServer = '{"jsonrpc":"2.0","id":1,"result":{"serverInfo":{"name":"unrelated-mcp","version":"1.0"}}}'

if (-not (Test-McpInitializeResponse $MatchingJson)) { throw "Matching JSON response was rejected." }
if (-not (Test-McpInitializeResponse $MatchingSse)) { throw "Matching SSE response was rejected." }
if (Test-McpInitializeResponse $OtherServer) { throw "An unrelated MCP server was accepted." }
if (Test-McpInitializeResponse "not json") { throw "Malformed MCP response was accepted." }
$StopPath = Join-Path $Root "launcher\stop-managed-mcp.ps1"
$StopSource = Get-Content -LiteralPath $StopPath -Raw
$StopTokens = $null
$StopErrors = $null
[System.Management.Automation.Language.Parser]::ParseFile($StopPath, [ref]$StopTokens, [ref]$StopErrors) | Out-Null
if ($StopErrors.Count) { throw "Stop helper does not parse in Windows PowerShell 5.1." }
if ($StopSource.Contains('.Contains($ExpectedServer, [StringComparison]')) { throw "Stop helper uses a non-PS5.1 String.Contains overload." }
foreach ($Required in @("md-slide-tool-mcp-launcher", "Get-NetTCPConnection", "repository_root", "ConfirmedByUser", "StartTime", "Stop-Process -Id", "management information was preserved")) {
    if (-not $StopSource.Contains($Required)) { throw "Stop helper is missing the required guard: $Required" }
}
$StartSource = Get-Content -LiteralPath $LauncherPath -Raw
$StartTokens = $null
$StartErrors = $null
[System.Management.Automation.Language.Parser]::ParseFile($LauncherPath, [ref]$StartTokens, [ref]$StartErrors) | Out-Null
if ($StartErrors.Count) { throw "Start helper does not parse in Windows PowerShell 5.1." }
foreach ($Required in @("Test-ManagedMcpForRepository", '-or (Test-ManagedMcpForRepository)', "mcp_root_unverified")) {
    if (-not $StartSource.Contains($Required)) { throw "Start helper does not enforce selected repository identity: $Required" }
}
foreach ($Required in @('$InitializeResponded = $true', 'if (Test-ManagedMcpForRepository)', 'MCP server is ready at $McpUrl and matches this repository.', 'The MCP service responded, but its process identity, listener, or repository root could not be confirmed.')) {
    if (-not $StartSource.Contains($Required)) { throw "New MCP readiness does not require repository identity verification: $Required" }
}
$LauncherUiPath = Join-Path $Root "launcher\MdSlideTool.Launcher\Program.cs"
$LauncherUiSource = Get-Content -LiteralPath $LauncherUiPath -Raw
if (-not [regex]::IsMatch($LauncherUiSource, 'private void ShowSettings\(\)\s*\{\s*if \(busy\)\s*\{\s*ShowBusySettingsMessage\(\);\s*return;')) { throw "Settings can be opened while launcher work is busy." }
if (-not [regex]::IsMatch($LauncherUiSource, 'save\.Click\s*\+=\s*\(_,\s*_\)\s*=>\s*\{\s*if \(busy\)\s*\{\s*ShowBusySettingsMessage\(form\);\s*return;')) { throw "Settings can be saved while launcher work is busy." }
if (-not [regex]::IsMatch($LauncherUiSource, 'ShowBusySettingsMessage\(IWin32Window\? owner = null\).*MessageBox\.Show\(owner \?\? this,')) { throw "Busy settings feedback helper is missing." }
$PreviousLocalAppData = $env:LOCALAPPDATA
$TestLocalAppData = Join-Path $Root ".tmp-launcher-stop-test"
try {
    $env:LOCALAPPDATA = $TestLocalAppData
    $TestState = Join-Path $TestLocalAppData "md-slide-tool\launcher"
    New-Item -ItemType Directory -Force -Path $TestState | Out-Null
    Set-Content -LiteralPath (Join-Path $TestState "mcp-server.pid") -Value "2147483647" -Encoding ascii
    @{ pid = 2147483647; start_time_utc = [DateTime]::UtcNow.ToString("O"); executable = (Join-Path $Root ".venv-mcp\Scripts\python.exe"); server_script = (Join-Path $Root "mcp\server.py"); repository_root = $Root } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $TestState "mcp-server.identity.json") -Encoding utf8
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $StopPath -RepositoryRoot $Root -CheckOnly | Out-Null
    if ($LASTEXITCODE -ne 3) { throw "A stale PID was not rejected safely (exit code $LASTEXITCODE)." }
    if (-not (Test-Path (Join-Path $TestState "mcp-server.pid")) -or -not (Test-Path (Join-Path $TestState "mcp-server.identity.json"))) { throw "Stale management information was deleted." }
} finally {
    $env:LOCALAPPDATA = $PreviousLocalAppData
    if (Test-Path $TestLocalAppData) { Remove-Item -LiteralPath $TestLocalAppData -Recurse -Force }
}
Write-Output "Launcher parser, MCP identity, start/stop, busy settings, and startup root checks: PASS (23 assertions)"
