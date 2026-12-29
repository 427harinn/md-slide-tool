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
$IdentityPath = Join-Path $Root "launcher\managed-mcp-identity.ps1"
$IdentitySource = Get-Content -LiteralPath $IdentityPath -Raw
$StopTokens = $null
$StopErrors = $null
[System.Management.Automation.Language.Parser]::ParseFile($StopPath, [ref]$StopTokens, [ref]$StopErrors) | Out-Null
if ($StopErrors.Count) { throw "Stop helper does not parse in Windows PowerShell 5.1." }
if ($StopSource.Contains('.Contains($ExpectedServer, [StringComparison]')) { throw "Stop helper uses a non-PS5.1 String.Contains overload." }
foreach ($Required in @("md-slide-tool-mcp-launcher", "ConfirmedByUser", "StartTime", "Stop-Process -Id", "management information was preserved")) {
    if (-not $StopSource.Contains($Required)) { throw "Stop helper is missing the required guard: $Required" }
}
foreach ($Required in @("launcher_pid", "server_pid", "server_start_time_utc", "server_executable", "launcher_start_time_utc", "launcher_executable", "server_script", 'ParentPid -ne $Launcher.Pid', 'Test-ManagedMcpListener $Server.Pid $Port')) {
    if (-not $IdentitySource.Contains($Required)) { throw "Shared identity verification is missing the parent/listener guard: $Required" }
}
if (-not $StopSource.Contains('Stop-Process -Id $Current.Server.Pid') -or -not $StopSource.Contains('Stop-Process -Id $Current.Launcher.Pid')) { throw "Stop helper does not stop both verified process identities." }
if ($StopSource.IndexOf('Stop-Process -Id $Current.Server.Pid') -gt $StopSource.IndexOf('Stop-Process -Id $Current.Launcher.Pid')) { throw "Stop helper must stop the listener child before its launcher parent." }
if ($StopSource.IndexOf('Stop-Process -Id $Current.Launcher.Pid') -gt $StopSource.IndexOf('$EndpointStillListening =')) { throw "Stop helper must verify/stop the launcher before checking the final endpoint state." }
$StartSource = Get-Content -LiteralPath $LauncherPath -Raw
$StartTokens = $null
$StartErrors = $null
[System.Management.Automation.Language.Parser]::ParseFile($LauncherPath, [ref]$StartTokens, [ref]$StartErrors) | Out-Null
if ($StartErrors.Count) { throw "Start helper does not parse in Windows PowerShell 5.1." }
foreach ($Required in @("Test-ManagedMcpForRepository", '-or (Test-ManagedMcpForRepository)', "mcp_root_unverified", "Find-ManagedMcpListenerProcess", "launcher_pid =", "server_pid =", "server_start_time_utc", "server_executable")) {
    if (-not $StartSource.Contains($Required)) { throw "Start helper does not enforce selected repository identity: $Required" }
}
foreach ($Required in @('$InitializeResponded = $true', 'Test-ManagedMcpForRepository', 'MCP server is ready at $McpUrl and matches this repository.', 'The MCP service responded, but its process identity, listener, or repository root could not be confirmed.')) {
    if (-not $StartSource.Contains($Required)) { throw "New MCP readiness does not require repository identity verification: $Required" }
}
$LauncherUiPath = Join-Path $Root "launcher\MdSlideTool.Launcher\Program.cs"
$LauncherUiSource = [System.IO.File]::ReadAllText($LauncherUiPath, [System.Text.Encoding]::UTF8)
$GetCSharpMethodBody = {
    param([string]$Name)
    $Pattern = '(?s)private\s+(?:async\s+)?(?:void|Task(?:<[^>]+>)?)\s+' + [regex]::Escape($Name) + '\s*\([^)]*\)\s*\{(?<body>.*?)\r?\n    \}'
    $Match = [regex]::Match($LauncherUiSource, $Pattern)
    if (-not $Match.Success) { throw "Launcher method was not found: $Name" }
    return $Match.Groups["body"].Value
}
$RefreshStateBody = & $GetCSharpMethodBody "RefreshStateAsync"
$InvalidateObservationBody = & $GetCSharpMethodBody "InvalidateObservation"
$ObserveStateBody = & $GetCSharpMethodBody "ObserveStateAsync"
$StopServiceBody = & $GetCSharpMethodBody "StopService"
$ShowDetailsBody = & $GetCSharpMethodBody "ShowDetailsAsync"
if (-not [regex]::IsMatch($LauncherUiSource, 'private void ShowSettings\(\)\s*\{\s*if \(busy\)\s*\{\s*ShowBusySettingsMessage\(\);\s*return;')) { throw "Settings can be opened while launcher work is busy." }
if (-not [regex]::IsMatch($LauncherUiSource, 'save\.Click\s*\+=\s*\(_,\s*_\)\s*=>\s*\{\s*if \(busy\)\s*\{\s*ShowBusySettingsMessage\(form\);\s*return;')) { throw "Settings can be saved while launcher work is busy." }
if (-not [regex]::IsMatch($LauncherUiSource, 'ShowBusySettingsMessage\(IWin32Window\? owner = null\).*MessageBox\.Show\(owner \?\? this,')) { throw "Busy settings feedback helper is missing." }
foreach ($Required in @('process.Exited +=', 'process.OutputDataReceived -= stdoutHandler', 'process.ErrorDataReceived -= stderrHandler', 'if (process.HasExited) exited.TrySetResult()', 'checkOnlyGate.WaitAsync(deadline, cancellationToken)', 'deadlineCancellation.CancelAfter(remaining)', 'process.Kill(entireProcessTree: false)', 'await exited', 'observationCancellation?.Cancel()', 'Task.Delay(TimeSpan.FromSeconds(2))', 'process.WaitForExitAsync(); processExited = true', 'event=T0', 'event=T1; source=launcher_progress', 'event=T2; exit_code=', 'event=stream-eof-timeout', 'event=T3')) {
    if (-not $LauncherUiSource.Contains($Required)) { throw "Launcher is missing bounded lifecycle behavior or diagnostic event: $Required" }
}
$CheckIdentityBody = & $GetCSharpMethodBody "CheckManagedIdentityAsync"
$RunCheckOnlyBody = & $GetCSharpMethodBody "RunCheckOnlyAsync"
if (-not $CheckIdentityBody.Contains('finally { checkOnlyGate.Release(); }') -or -not $CheckIdentityBody.Contains('return await RunCheckOnlyAsync(root, deadlineCancellation.Token);')) { throw "CheckOnly serialization must remain held until its child has exited." }
if (-not $RunCheckOnlyBody.Contains('cancellationToken.Register') -or -not $RunCheckOnlyBody.Contains('process.Kill(entireProcessTree: false)') -or -not $RunCheckOnlyBody.Contains('await exited') -or -not $RunCheckOnlyBody.Contains('if (cancellationToken.IsCancellationRequested) return (IdentityState.Timeout, null);')) { throw "CheckOnly deadline must stop only its own child and wait for its exit before reporting timeout." }
if (-not $LauncherUiSource.Contains('exitCode == 0 ? await ObserveStateAsync')) { throw "A failed launch can be replaced by a later MCP observation." }
if (-not $LauncherUiSource.Contains('private Task<LauncherObservation> ObserveStateAsync')) { throw "State recognition does not use the shared asynchronous observation path." }
if (-not $LauncherUiSource.Contains('event=initialize; result=') -or -not $LauncherUiSource.Contains('event=identity; result=') -or -not $LauncherUiSource.Contains('catch (JsonException) { return InitializeState.Error; }')) { throw "Initialize and identity diagnostics are not separated." }
if (-not $LauncherUiSource.Contains('event=identity; result=(?:matching|mismatch|mutexbusy|timeout|error)')) { throw "Safe diagnostic tail does not allow the identity result event." }
if (-not [regex]::IsMatch($LauncherUiSource, 'stopButton\s*=\s*new\(\)\s*\{[^}]*Enabled\s*=\s*false') -or -not [regex]::IsMatch($LauncherUiSource, 'copyButton\s*=\s*new\(\)\s*\{[^}]*Enabled\s*=\s*false')) { throw "Stop and copy must start disabled before the first observation." }
if (-not [regex]::IsMatch($LauncherUiSource, 'refreshButton\.Click\s*\+=\s*\(_?,\s*_?\)\s*=>\s*\{\s*if \(!busy\)\s*_\s*=\s*RefreshStateAsync\(\);\s*\}')) { throw "The idle refresh action must refresh service state as well as decks." }
foreach ($Required in @('LauncherObservation.Unknown(', 'status.Text = "● 状態を確認中／未確認";', 'status.ForeColor = Color.DimGray;', 'explanation.Text = "サービス状態を確認しています。照合が完了するまで操作できません。";', 'stopButton.Enabled = false;', 'copyButton.Enabled = false;')) {
    if (-not $InvalidateObservationBody.Contains($Required)) { throw "Observation invalidation is missing: $Required" }
}
foreach ($Required in @('MCP応答はありますが、選択した保存先の管理対象とは確認できていません。停止操作は無効です。\n次にすること：設定で起動元の保存先を選ぶか、起動元の管理元でサービスを停止してから［再表示］してください。', 'MCP initialize応答を確認できません。プロセス停止とは限りません。\n次にすること：しばらく待って［再表示］し、続く場合は［接続・エラーの詳細］を確認してください。')) {
    if (-not $LauncherUiSource.Contains($Required)) { throw "Launcher state guidance is missing: $Required" }
}
if (-not $RefreshStateBody.Contains('InvalidateObservation();') -or -not $RefreshStateBody.Contains('var state = await ObserveStateAsync(root, generation);')) { throw "Idle state refresh must invalidate the cached match and await one current observation." }
if (-not $ObserveStateBody.Contains('observationTask is not { IsCompleted: false }') -or -not $ObserveStateBody.Contains('observationGeneration != generation') -or -not $ObserveStateBody.Contains('observationGeneration != operationGeneration')) { throw "Only a running observation from the saved matching generation may be shared." }
if (-not [regex]::IsMatch($LauncherUiSource, 'observationGeneration\s*=\s*generation;\s*observationCancellation\s*=\s*new CancellationTokenSource\(\);\s*observationTask\s*=\s*ProbeStateAsync')) { throw "A new observation must save its generation when it starts." }
$SettingsSaveMatch = [regex]::Match($LauncherUiSource, 'save\.Click\s*\+=\s*\(_?,\s*_?\)\s*=>\s*\{(?<body>.*?)\};')
if (-not $SettingsSaveMatch.Success -or $SettingsSaveMatch.Groups['body'].Value.IndexOf('InvalidateObservation();') -lt 0 -or $SettingsSaveMatch.Groups['body'].Value.IndexOf('InvalidateObservation();') -gt $SettingsSaveMatch.Groups['body'].Value.IndexOf('++operationGeneration;')) { throw "Settings save must invalidate the old match before changing its generation/root." }
$StopConfirm = $StopServiceBody.IndexOf('if (confirm != DialogResult.Yes) return;')
$StopInvalidate = $StopServiceBody.IndexOf('InvalidateObservation();')
if ($StopConfirm -lt 0 -or $StopInvalidate -le $StopConfirm) { throw "Stopping must invalidate the old match immediately after the user confirms." }
$StopFinally = [regex]::Match($StopServiceBody, 'finally\s*\{(?<body>[^}]*)\}')
if (-not $StopFinally.Success -or $StopFinally.Groups['body'].Value.IndexOf('InvalidateObservation();') -lt 0 -or $StopFinally.Groups['body'].Value.IndexOf('InvalidateObservation();') -gt $StopFinally.Groups['body'].Value.IndexOf('busy = false;')) { throw "Stopping must invalidate its old match before clearing busy." }
if ($ShowDetailsBody.Contains('ObserveStateAsync(') -or -not $ShowDetailsBody.Contains('if (!busy) detailState = await RefreshStateAsync();') -or -not $ShowDetailsBody.Contains('else if (observationTask is { IsCompleted: false } inProgress) detailState = await inProgress;')) { throw "Details must reuse one refreshed result while idle and share current work while busy." }
if (-not $StopSource.Contains('$MutexWaitSeconds = if ($CheckOnly) { 2 } else { 30 }')) { throw "CheckOnly must use a short mutex wait while real stop retains 30 seconds." }
$PreviousLocalAppData = $env:LOCALAPPDATA
$TestLocalAppData = Join-Path $Root ".tmp-launcher-stop-test"
$IsolatedMutexName = "Local\md-slide-tool-test-$([Guid]::NewGuid().ToString('N'))"
try {
    $env:LOCALAPPDATA = $TestLocalAppData
    $TestState = Join-Path $TestLocalAppData "md-slide-tool\launcher"
    New-Item -ItemType Directory -Force -Path $TestState | Out-Null
    $IsolatedStopPath = Join-Path $TestLocalAppData "stop-managed-mcp.ps1"
    (Get-Content -LiteralPath $StopPath -Raw).Replace('Local\md-slide-tool-mcp-launcher', $IsolatedMutexName) | Set-Content -LiteralPath $IsolatedStopPath -Encoding utf8
    Copy-Item -LiteralPath $IdentityPath -Destination (Join-Path $TestLocalAppData "managed-mcp-identity.ps1")
    Set-Content -LiteralPath (Join-Path $TestState "mcp-server.pid") -Value "2147483647" -Encoding ascii
    @{ pid = 2147483647; start_time_utc = [DateTime]::UtcNow.ToString("O"); executable = (Join-Path $Root ".venv-mcp\Scripts\python.exe"); server_script = (Join-Path $Root "mcp\server.py"); repository_root = $Root } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $TestState "mcp-server.identity.json") -Encoding utf8
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $IsolatedStopPath -RepositoryRoot $Root -CheckOnly | Out-Null
    if ($LASTEXITCODE -ne 3) { throw "A stale PID was not rejected safely (exit code $LASTEXITCODE)." }
    if (-not (Test-Path (Join-Path $TestState "mcp-server.pid")) -or -not (Test-Path (Join-Path $TestState "mcp-server.identity.json"))) { throw "Stale management information was deleted." }
    $Mutex = [System.Threading.Mutex]::new($false, $IsolatedMutexName)
    if (-not $Mutex.WaitOne(0)) { throw "Could not acquire the isolated test mutex." }
    try {
        $Timer = [Diagnostics.Stopwatch]::StartNew()
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $IsolatedStopPath -RepositoryRoot $Root -CheckOnly | Out-Null
        $Timer.Stop()
        if ($LASTEXITCODE -ne 5) { throw "CheckOnly mutex contention returned exit $LASTEXITCODE instead of 5." }
        if ($Timer.Elapsed.TotalSeconds -lt 1.5 -or $Timer.Elapsed.TotalSeconds -gt 4) { throw "CheckOnly mutex wait was outside the expected 2-second bound: $($Timer.Elapsed.TotalSeconds)." }
    } finally { $Mutex.ReleaseMutex(); $Mutex.Dispose() }
} finally {
    $env:LOCALAPPDATA = $PreviousLocalAppData
    if (Test-Path $TestLocalAppData) { Remove-Item -LiteralPath $TestLocalAppData -Recurse -Force }
}
Write-Output "Launcher parser, two-process MCP identity, parent/listener checks, safe stop ordering, state refresh/invalidation, generation sharing, busy settings, and startup root checks: PASS"
