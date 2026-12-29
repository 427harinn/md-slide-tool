function Get-ManagedMcpProcess([int]$ProcessId) {
    $Info = Get-CimInstance Win32_Process -Filter "ProcessId = $ProcessId" -ErrorAction SilentlyContinue
    if (-not $Info) { return $null }
    try {
        $Process = [Diagnostics.Process]::GetProcessById($ProcessId)
        return [pscustomobject]@{
            Pid = $ProcessId
            ParentPid = [int]$Info.ParentProcessId
            Executable = [IO.Path]::GetFullPath([string]$Info.ExecutablePath)
            CommandLine = [string]$Info.CommandLine
            StartTime = $Process.StartTime.ToUniversalTime()
        }
    } catch { return $null }
}

function Test-ManagedMcpListener([int]$ServerPid, [int]$Port) {
    return (@(Get-NetTCPConnection -State Listen -LocalPort $Port -ErrorAction SilentlyContinue | Where-Object { $_.OwningProcess -eq $ServerPid }).Count -gt 0)
}

function Test-ManagedMcpIdentity([string]$RepositoryRoot, [int]$Port, [object]$Identity, [int]$PidFileValue) {
    if (-not $Identity -or $null -eq $Identity.launcher_pid -or $null -eq $Identity.server_pid) { return $null }
    try {
        if ([int]$Identity.launcher_pid -ne $PidFileValue) { return $null }
        $ExpectedRoot = [IO.Path]::GetFullPath($RepositoryRoot)
        $ExpectedPython = [IO.Path]::GetFullPath((Join-Path $ExpectedRoot ".venv-mcp\Scripts\python.exe"))
        $ExpectedServer = [IO.Path]::GetFullPath((Join-Path $ExpectedRoot "mcp\server.py"))
        if (-not [StringComparer]::OrdinalIgnoreCase.Equals([IO.Path]::GetFullPath([string]$Identity.repository_root), $ExpectedRoot)) { return $null }
        if (-not [StringComparer]::OrdinalIgnoreCase.Equals([IO.Path]::GetFullPath([string]$Identity.server_script), $ExpectedServer)) { return $null }

        $Launcher = Get-ManagedMcpProcess ([int]$Identity.launcher_pid)
        $Server = Get-ManagedMcpProcess ([int]$Identity.server_pid)
        if (-not $Launcher -or -not $Server -or $Server.ParentPid -ne $Launcher.Pid) { return $null }
        if (-not [StringComparer]::OrdinalIgnoreCase.Equals($Launcher.Executable, $ExpectedPython)) { return $null }
        if (-not [StringComparer]::OrdinalIgnoreCase.Equals($Launcher.Executable, [IO.Path]::GetFullPath([string]$Identity.launcher_executable))) { return $null }
        if (-not [StringComparer]::OrdinalIgnoreCase.Equals($Server.Executable, [IO.Path]::GetFullPath([string]$Identity.server_executable))) { return $null }

        $ServerToken = '(?:^|\s)-u\s+(?:"' + [Regex]::Escape($ExpectedServer) + '"|' + [Regex]::Escape($ExpectedServer) + ')(?=\s|$)'
        if (-not [Regex]::IsMatch($Server.CommandLine, $ServerToken, [Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant)) { return $null }
        $LauncherStart = [DateTimeOffset]::Parse([string]$Identity.launcher_start_time_utc).UtcDateTime
        $ServerStart = [DateTimeOffset]::Parse([string]$Identity.server_start_time_utc).UtcDateTime
        if ([Math]::Abs(($Launcher.StartTime - $LauncherStart).TotalSeconds) -ge 2) { return $null }
        if ([Math]::Abs(($Server.StartTime - $ServerStart).TotalSeconds) -ge 2) { return $null }
        if (-not (Test-ManagedMcpListener $Server.Pid $Port)) { return $null }
        return [pscustomobject]@{ Launcher = $Launcher; Server = $Server; ServerScript = $ExpectedServer }
    } catch { return $null }
}

function Find-ManagedMcpListenerProcess([int]$LauncherPid, [string]$RepositoryRoot, [int]$Port) {
    $ExpectedRoot = [IO.Path]::GetFullPath($RepositoryRoot)
    $ExpectedServer = [IO.Path]::GetFullPath((Join-Path $ExpectedRoot "mcp\server.py"))
    $Launcher = Get-ManagedMcpProcess $LauncherPid
    $ExpectedPython = [IO.Path]::GetFullPath((Join-Path $ExpectedRoot ".venv-mcp\Scripts\python.exe"))
    if (-not $Launcher -or -not [StringComparer]::OrdinalIgnoreCase.Equals($Launcher.Executable, $ExpectedPython)) { return $null }
    foreach ($Listener in @(Get-NetTCPConnection -State Listen -LocalPort $Port -ErrorAction SilentlyContinue)) {
        $Server = Get-ManagedMcpProcess ([int]$Listener.OwningProcess)
        if (-not $Server -or $Server.ParentPid -ne $LauncherPid) { continue }
        $Token = '(?:^|\s)-u\s+(?:"' + [Regex]::Escape($ExpectedServer) + '"|' + [Regex]::Escape($ExpectedServer) + ')(?=\s|$)'
        if ([Regex]::IsMatch($Server.CommandLine, $Token, [Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant)) {
            return [pscustomobject]@{ Launcher = $Launcher; Server = $Server; ServerScript = $ExpectedServer }
        }
    }
    return $null
}
