param([Parameter(Mandatory = $true)][string]$RepositoryRoot, [switch]$CheckOnly)
$ErrorActionPreference = "Stop"
$StateRoot = Join-Path $env:LOCALAPPDATA "md-slide-tool\launcher"
$PidFile = Join-Path $StateRoot "mcp-server.pid"
$IdentityFile = Join-Path $StateRoot "mcp-server.identity.json"
if (-not (Test-Path -LiteralPath $PidFile -PathType Leaf)) { Write-Output "No launcher PID file."; exit 2 }
try { $ManagedPid = [int](Get-Content -LiteralPath $PidFile -Raw).Trim() } catch { Write-Output "PID file is invalid."; exit 2 }
if (-not (Test-Path -LiteralPath $IdentityFile -PathType Leaf)) { Write-Output "Managed process identity is missing; nothing was stopped."; exit 3 }
try { $Identity = Get-Content -LiteralPath $IdentityFile -Raw | ConvertFrom-Json } catch { Write-Output "Managed process identity is invalid."; exit 3 }
if ([int]$Identity.pid -ne $ManagedPid) { Write-Output "PID file and process identity do not match."; exit 3 }
$ProcessInfo = Get-CimInstance Win32_Process -Filter "ProcessId = $ManagedPid" -ErrorAction SilentlyContinue
if (-not $ProcessInfo) {
    Write-Output "Managed process is no longer running."
    if ($CheckOnly) { exit 3 }
    Remove-Item -LiteralPath $PidFile -Force
    Remove-Item -LiteralPath $IdentityFile -Force
    exit 4
}
$ExpectedPython = [IO.Path]::GetFullPath((Join-Path $RepositoryRoot ".venv-mcp\Scripts\python.exe"))
$ExpectedServer = [IO.Path]::GetFullPath((Join-Path $RepositoryRoot "mcp\server.py"))
$ActualExecutable = if ($ProcessInfo.ExecutablePath) { [IO.Path]::GetFullPath($ProcessInfo.ExecutablePath) } else { "" }
$CommandLine = [string]$ProcessInfo.CommandLine
try { $RunningProcess = [Diagnostics.Process]::GetProcessById($ManagedPid); $ActualStartTime = $RunningProcess.StartTime.ToUniversalTime() } catch { Write-Output "Process start time is unavailable; nothing was stopped."; exit 3 }
$RecordedStartTime = [DateTimeOffset]::Parse([string]$Identity.start_time_utc).UtcDateTime
$StartTimeMatches = [Math]::Abs(($ActualStartTime - $RecordedStartTime).TotalSeconds) -lt 2
if (-not $StartTimeMatches -or -not [string]::Equals($ActualExecutable, $ExpectedPython, [StringComparison]::OrdinalIgnoreCase) -or -not [string]::Equals([IO.Path]::GetFullPath([string]$Identity.executable), $ExpectedPython, [StringComparison]::OrdinalIgnoreCase) -or -not [string]::Equals([IO.Path]::GetFullPath([string]$Identity.server_script), $ExpectedServer, [StringComparison]::OrdinalIgnoreCase) -or -not $CommandLine.Contains($ExpectedServer, [StringComparison]::OrdinalIgnoreCase)) {
    Write-Output "PID does not match this repository's MCP process; nothing was stopped."
    exit 3
}
if ($CheckOnly) { exit 0 }
Stop-Process -Id $ManagedPid -Force
Remove-Item -LiteralPath $PidFile -Force
Remove-Item -LiteralPath $IdentityFile -Force
Write-Output "Stopped the verified MCP process. Docker Desktop remains running."
