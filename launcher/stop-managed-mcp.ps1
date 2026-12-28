param([Parameter(Mandatory = $true)][string]$RepositoryRoot, [switch]$CheckOnly, [switch]$ConfirmedByUser)
$ErrorActionPreference = "Stop"
$StateRoot = Join-Path $env:LOCALAPPDATA "md-slide-tool\launcher"
$PidFile = Join-Path $StateRoot "mcp-server.pid"
$IdentityFile = Join-Path $StateRoot "mcp-server.identity.json"
. (Join-Path $PSScriptRoot "managed-mcp-identity.ps1")
$Mutex = $null
$MutexAcquired = $false

function Get-VerifiedManagedProcess {
    if (-not (Test-Path -LiteralPath $PidFile -PathType Leaf)) { return $null }
    try { $ManagedPid = [int](Get-Content -LiteralPath $PidFile -Raw).Trim() } catch { return $null }
    if (-not (Test-Path -LiteralPath $IdentityFile -PathType Leaf)) { return $null }
    try { $Identity = Get-Content -LiteralPath $IdentityFile -Raw | ConvertFrom-Json } catch { return $null }
    return (Test-ManagedMcpIdentity $RepositoryRoot 8765 $Identity $ManagedPid)
}

try {
    $Mutex = [System.Threading.Mutex]::new($false, 'Local\md-slide-tool-mcp-launcher')
    $MutexWaitSeconds = if ($CheckOnly) { 2 } else { 30 }
    try { $MutexAcquired = $Mutex.WaitOne([TimeSpan]::FromSeconds($MutexWaitSeconds)) } catch [System.Threading.AbandonedMutexException] { $MutexAcquired = $true }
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
    if (-not $Current -or $Current.Launcher.StartTime -ne $Managed.Launcher.StartTime -or $Current.Server.StartTime -ne $Managed.Server.StartTime) {
        Write-Output "The managed process changed before stop; nothing was stopped and management information was preserved."
        exit 3
    }
    Stop-Process -Id $Current.Server.Pid -ErrorAction Stop
    $Deadline = (Get-Date).AddSeconds(10)
    do {
        Start-Sleep -Milliseconds 250
        $StillRunning = Get-Process -Id $Current.Server.Pid -ErrorAction SilentlyContinue
        $StillListening = Test-ManagedMcpListener $Current.Server.Pid 8765
    } while (($StillRunning -or $StillListening) -and (Get-Date) -lt $Deadline)
    if ($StillRunning -or $StillListening) {
        Write-Output "The process or its listener is still present; management information was preserved."
        exit 6
    }
    $LauncherStillRunning = Get-Process -Id $Current.Launcher.Pid -ErrorAction SilentlyContinue
    if ($LauncherStillRunning) {
        $LauncherNow = Get-ManagedMcpProcess $Current.Launcher.Pid
        if (-not $LauncherNow -or $LauncherNow.StartTime -ne $Current.Launcher.StartTime -or -not [StringComparer]::OrdinalIgnoreCase.Equals($LauncherNow.Executable, $Current.Launcher.Executable)) {
            Write-Output "The launcher process changed before cleanup; management information was preserved."
            exit 3
        }
        Stop-Process -Id $Current.Launcher.Pid -ErrorAction Stop
        $LauncherDeadline = (Get-Date).AddSeconds(10)
        do {
            Start-Sleep -Milliseconds 250
            $LauncherStillRunning = Get-Process -Id $Current.Launcher.Pid -ErrorAction SilentlyContinue
        } while ($LauncherStillRunning -and (Get-Date) -lt $LauncherDeadline)
        if ($LauncherStillRunning) {
            Write-Output "The launcher process is still present; management information was preserved."
            exit 6
        }
    }
    $EndpointStillListening = @(Get-NetTCPConnection -State Listen -LocalPort 8765 -ErrorAction SilentlyContinue).Count -gt 0
    if ($EndpointStillListening) {
        Write-Output "Port 8765 still has a listener; management information was preserved."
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
