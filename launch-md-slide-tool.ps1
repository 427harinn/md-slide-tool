$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$DockerTimeoutSeconds = 300
$McpTimeoutSeconds = 30
$McpPort = 8765
$McpUrl = "http://127.0.0.1:$McpPort/mcp"
$StateRoot = Join-Path $env:LOCALAPPDATA "md-slide-tool\launcher"
$VenvPython = Join-Path $Root ".venv-mcp\Scripts\python.exe"

function Write-Status([string]$Message) {
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] $Message"
}

function Test-TcpPort([int]$Port) {
    $Client = [System.Net.Sockets.TcpClient]::new()
    try {
        $Connect = $Client.BeginConnect("127.0.0.1", $Port, $null, $null)
        if (-not $Connect.AsyncWaitHandle.WaitOne(500)) { return $false }
        $Client.EndConnect($Connect)
        return $true
    } catch {
        return $false
    } finally {
        $Client.Dispose()
    }
}

function Test-McpInitializeResponse([string]$Content) {
    $Payload = $Content
    if ($Content -match '(?m)^data:\s*(\{.*\})\s*$') {
        $Payload = $Matches[1]
    }
    try {
        $Message = $Payload | ConvertFrom-Json -ErrorAction Stop
        return ($Message.result.serverInfo.name -eq "md-slide-tool")
    } catch {
        return $false
    }
}

function Test-McpEndpoint {
    if (-not (Test-TcpPort $McpPort)) { return $false }
    $Body = '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-03-26","capabilities":{},"clientInfo":{"name":"md-slide-tool-launcher","version":"1.0"}}}'
    $SessionId = $null
    try {
        $Headers = @{ Accept = "application/json, text/event-stream" }
        $Response = Invoke-WebRequest -Uri $McpUrl -Method Post -ContentType "application/json" -Headers $Headers -Body $Body -TimeoutSec 3 -UseBasicParsing -ErrorAction Stop
        $SessionId = $Response.Headers["Mcp-Session-Id"]
        return ($Response.StatusCode -eq 200 -and (Test-McpInitializeResponse $Response.Content))
    } catch {
        return $false
    } finally {
        if ($SessionId) {
            try {
                Invoke-WebRequest -Uri $McpUrl -Method Delete -Headers @{ "MCP-Session-Id" = $SessionId } -TimeoutSec 3 -UseBasicParsing -ErrorAction Stop | Out-Null
            } catch {
                Write-Status "Could not close the temporary MCP health-check session."
            }
        }
    }
}

function Get-DockerCli {
    $Command = Get-Command docker.exe -ErrorAction SilentlyContinue
    if ($Command) { return $Command.Source }
    $DefaultPath = Join-Path $env:ProgramFiles "Docker\Docker\resources\bin\docker.exe"
    if (Test-Path -LiteralPath $DefaultPath) { return $DefaultPath }
    throw "Docker CLI was not found. Install Docker Desktop, then click this launcher again."
}

function Test-DockerEngine([string]$DockerCli) {
    try {
        $null = & $DockerCli info 2>$null
        return ($LASTEXITCODE -eq 0)
    } catch {
        return $false
    }
}

function Start-DockerDesktop {
    $Desktop = Get-Process -Name "Docker Desktop" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($Desktop) {
        Write-Status "Docker Desktop is already open. Waiting for Docker Engine..."
        return
    }

    $Candidates = @(
        (Join-Path $env:ProgramFiles "Docker\Docker\Docker Desktop.exe"),
        (Join-Path $env:LOCALAPPDATA "Programs\Docker\Docker\Docker Desktop.exe")
    )
    $DesktopPath = $Candidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $DesktopPath) {
        throw "Docker Desktop was not found. Install Docker Desktop, then click this launcher again."
    }
    Write-Status "Starting Docker Desktop..."
    Start-Process -FilePath $DesktopPath | Out-Null
}

function Ensure-DockerEngine([string]$DockerCli) {
    if (Test-DockerEngine $DockerCli) {
        Write-Status "Docker Engine is ready."
        return
    }

    Start-DockerDesktop
    Write-Status "Waiting for Docker Engine (up to $DockerTimeoutSeconds seconds)..."
    $Deadline = (Get-Date).AddSeconds($DockerTimeoutSeconds)
    while ((Get-Date) -lt $Deadline) {
        if (Test-DockerEngine $DockerCli) {
            Write-Status "Docker Engine is ready."
            return
        }
        Start-Sleep -Seconds 3
    }
    throw "Docker Engine did not become ready within $DockerTimeoutSeconds seconds. Open Docker Desktop and check its status, then click this launcher again."
}

function Get-PythonCommand {
    $Py = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($Py) { return @{ File = $Py.Source; Args = @("-3") } }
    $Python = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($Python) { return @{ File = $Python.Source; Args = @() } }
    throw "Python 3 was not found. Install Python 3, enable its command-line launcher, then click again."
}

function Ensure-McpDependencies {
    if (-not (Test-Path -LiteralPath $VenvPython)) {
        Write-Status "Creating a local Python environment for the MCP server..."
        $Python = Get-PythonCommand
        & $Python.File @($Python.Args) -m venv (Join-Path $Root ".venv-mcp")
        if ($LASTEXITCODE -ne 0) { throw "Could not create .venv-mcp. Check that Python 3 is installed correctly." }
    }

    & $VenvPython -c "import mcp.server.fastmcp, pptx, PIL"
    if ($LASTEXITCODE -eq 0) { return }

    Write-Status "Installing the MCP server's Python dependencies (first run only)..."
    & $VenvPython -m pip install -r (Join-Path $Root "mcp\requirements.txt")
    if ($LASTEXITCODE -ne 0) {
        throw "Could not install MCP dependencies. Check your network connection and retry. Details: $StateRoot\mcp-stderr.log"
    }
}

function Start-McpServer {
    if (Test-McpEndpoint) {
        Write-Status "MCP server is already listening at $McpUrl. Reusing it."
        return
    }
    if (Test-TcpPort $McpPort) {
        throw "Port $McpPort is occupied by a service that did not answer the MCP health check. Stop that service and retry."
    }

    Ensure-McpDependencies
    New-Item -ItemType Directory -Force -Path $StateRoot | Out-Null
    $StdoutLog = Join-Path $StateRoot "mcp-stdout.log"
    $StderrLog = Join-Path $StateRoot "mcp-stderr.log"
    Write-Status "Starting the MCP server on loopback..."
    $ServerScript = '"{0}"' -f (Join-Path $Root "mcp\server.py")
    $PreviousDecksRoot = $env:MD_SLIDE_TOOL_DECKS
    try {
        $env:MD_SLIDE_TOOL_DECKS = Join-Path $Root "projects"
        $Server = Start-Process -FilePath $VenvPython -ArgumentList @("-u", $ServerScript) `
            -WorkingDirectory $Root -WindowStyle Hidden -PassThru `
            -RedirectStandardOutput $StdoutLog -RedirectStandardError $StderrLog
    } finally {
        $env:MD_SLIDE_TOOL_DECKS = $PreviousDecksRoot
    }
    Set-Content -LiteralPath (Join-Path $StateRoot "mcp-server.pid") -Value $Server.Id -Encoding ascii

    $Deadline = (Get-Date).AddSeconds($McpTimeoutSeconds)
    while ((Get-Date) -lt $Deadline) {
        if (Test-McpEndpoint) {
            Write-Status "MCP server is ready at $McpUrl."
            return
        }
        $Server.Refresh()
        if ($Server.HasExited) {
            $Tail = if (Test-Path -LiteralPath $StderrLog) { (Get-Content -LiteralPath $StderrLog -Tail 20) -join "`n" } else { "No server log is available." }
            throw "MCP server exited during startup. See $StderrLog`n$Tail"
        }
        Start-Sleep -Milliseconds 500
    }
    throw "MCP server did not listen on port $McpPort within $McpTimeoutSeconds seconds. See $StderrLog."
}

try {
    Write-Status "md-slide-tool launcher started."
    $DockerCli = Get-DockerCli
    Ensure-DockerEngine $DockerCli
    $McpMutex = [System.Threading.Mutex]::new($false, "Local\md-slide-tool-mcp-launcher")
    $MutexAcquired = $false
    try {
        try {
            $MutexAcquired = $McpMutex.WaitOne([TimeSpan]::FromSeconds(120))
        } catch [System.Threading.AbandonedMutexException] {
            $MutexAcquired = $true
        }
        if (-not $MutexAcquired) { throw "Another launcher is still starting the MCP server. Wait a moment and try again." }
        Start-McpServer
    } finally {
        if ($MutexAcquired) { $McpMutex.ReleaseMutex() }
        $McpMutex.Dispose()
    }
    Write-Status "All local services are ready. MCP endpoint: $McpUrl"
    Write-Host "This window can stay open. Close it to dismiss the status; the MCP server continues until stopped."
} catch {
    Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Check this message and the MCP logs under: $StateRoot" -ForegroundColor Yellow
    exit 1
}
