param([Parameter(Mandatory = $true)][string]$RepositoryRoot, [switch]$CheckOnly, [switch]$ConfirmedByUser)
$ErrorActionPreference = "Stop"
$StateRoot = Join-Path $env:LOCALAPPDATA "md-slide-tool\launcher"
$PidFile = Join-Path $StateRoot "mcp-server.pid"
$IdentityFile = Join-Path $StateRoot "mcp-server.identity.json"
$Mutex = $null
$MutexAcquired = $false

function Get-VerifiedManagedProcess {
    if (-not (Test-Path -LiteralPath $PidFile -PathType Leaf)) { return $null }
    try { $ManagedPid = [int](Get-Content -LiteralPath $PidFile -Raw).Trim() } catch { return $null }
    if (-not (Test-Path -LiteralPath $IdentityFile -PathType Leaf)) { return $null }
    try { $Identity = Get-Content -LiteralPath $IdentityFile -Raw | ConvertFrom-Json } catch { return $null }
    if ([int]$Identity.pid -ne $ManagedPid) { return $null }

    $ProcessInfo = Get-CimInstance Win32_Process -Filter "ProcessId = $ManagedPid" -ErrorAction SilentlyContinue
    if (-not $ProcessInfo) { return $null }
    $ExpectedPython = [IO.Path]::GetFullPath((Join-Path $RepositoryRoot ".venv-mcp\Scripts\python.exe"))
    $ExpectedServer = [IO.Path]::GetFullPath((Join-Path $RepositoryRoot "mcp\server.py"))
    try {
        $ActualExecutable = [IO.Path]::GetFullPath([string]$ProcessInfo.ExecutablePath)
        $ActualStartTime = [Diagnostics.Process]::GetProcessById($ManagedPid).StartTime.ToUniversalTime()
        $RecordedStartTime = [DateTimeOffset]::Parse([string]$Identity.start_time_utc).UtcDateTime
        $RecordedExecutable = [IO.Path]::GetFullPath([string]$Identity.executable)
        $RecordedServer = [IO.Path]::GetFullPath([string]$Identity.server_script)
    } catch { return $null }
    if ([string]::IsNullOrWhiteSpace([string]$Identity.repository_root)) { return $null }
    $CommandLine = [string]$ProcessInfo.CommandLine
    $ServerToken = '(?:^|\s)-u\s+(?:"' + [Regex]::Escape($ExpectedServer) + '"|' + [Regex]::Escape($ExpectedServer) + ')(?=\s|$)'
    $MatchesRoot = [StringComparer]::OrdinalIgnoreCase.Equals([IO.Path]::GetFullPath([string]$Identity.repository_root), [IO.Path]::GetFullPath($RepositoryRoot))
    $MatchesExecutable = [StringComparer]::OrdinalIgnoreCase.Equals($ActualExecutable, $ExpectedPython) -and [StringComparer]::OrdinalIgnoreCase.Equals($RecordedExecutable, $ExpectedPython)
    $MatchesServer = [StringComparer]::OrdinalIgnoreCase.Equals($RecordedServer, $ExpectedServer) -and [Regex]::IsMatch($CommandLine, $ServerToken, [Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant)
    $MatchesStart = [Math]::Abs(($ActualStartTime - $RecordedStartTime).TotalSeconds) -lt 2
    if (-not ($MatchesRoot -and $MatchesExecutable -and $MatchesServer -and $MatchesStart)) { return $null }

    $Listener = @(Get-NetTCPConnection -State Listen -LocalPort 8765 -ErrorAction SilentlyContinue | Where-Object { $_.OwningProcess -eq $ManagedPid })
    if ($Listener.Count -eq 0) { return $null }
    return [pscustomobject]@{ Pid = $ManagedPid; StartTime = $ActualStartTime; Executable = $ActualExecutable; Server = $ExpectedServer; ParentPid = [int]$ProcessInfo.ParentProcessId }
}

try {
    $Mutex = [System.Threading.Mutex]::new($false, 'Local\md-slide-tool-mcp-launcher')
    try { $MutexAcquired = $Mutex.WaitOne([TimeSpan]::FromSeconds(30)) } catch [System.Threading.AbandonedMutexException] { $MutexAcquired = $true }
    if (-not $MutexAcquired) { Write-Output "MCP start or stop is in progress; nothing was stopped."; exit 5 }

    $Managed = Get-VerifiedManagedProcess
    if (-not $Managed) {
        Write-Output "The recorded process identity does not match this repository and listener; nothing was stopped and management information was preserved."
        exit 3
    }
    if ($CheckOnly) { exit 0 }
    if (-not $ConfirmedByUser) { Write-Output "Explicit user confirmation is required; nothing was stopped."; exit 7 }

    # Re-read PID, start time, executable, arguments, repository, and listener immediately before stopping.
    $Current = Get-VerifiedManagedProcess
    if (-not $Current -or $Current.Pid -ne $Managed.Pid -or $Current.StartTime -ne $Managed.StartTime) {
        Write-Output "The managed process changed before stop; nothing was stopped and management information was preserved."
        exit 3
    }
    Stop-Process -Id $Current.Pid -ErrorAction Stop
    $Deadline = (Get-Date).AddSeconds(10)
    do {
        Start-Sleep -Milliseconds 250
        $StillRunning = Get-Process -Id $Current.Pid -ErrorAction SilentlyContinue
        $StillListening = @(Get-NetTCPConnection -State Listen -LocalPort 8765 -ErrorAction SilentlyContinue | Where-Object { $_.OwningProcess -eq $Current.Pid }).Count -gt 0
    } while (($StillRunning -or $StillListening) -and (Get-Date) -lt $Deadline)
    if ($StillRunning -or $StillListening) {
        Write-Output "The process or its listener is still present; management information was preserved."
        exit 6
    }
    Remove-Item -LiteralPath $PidFile -Force
    Remove-Item -LiteralPath $IdentityFile -Force
    Write-Output "Stopped the verified MCP process and confirmed its listener is gone. Docker Desktop remains running."
    exit 0
} finally {
    if ($MutexAcquired) { $Mutex.ReleaseMutex() }
    if ($Mutex) { $Mutex.Dispose() }
}
