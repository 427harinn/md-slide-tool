param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string] $ProjectFolder
)

$ErrorActionPreference = 'Stop'
$projectPath = (Resolve-Path -LiteralPath $ProjectFolder).Path
$stateFolder = Join-Path $projectPath '.md-slide-tool'
$requestPath = Join-Path $stateFolder 'reopen-request.json'

function Write-Log([string] $Message) {
    $timestamp = [DateTimeOffset]::Now.ToString('o')
    Write-Output "$timestamp $Message"
}

Write-Log "Watching $requestPath"

while ($true) {
    if (Test-Path -LiteralPath $requestPath -PathType Leaf) {
        try {
            $request = Get-Content -LiteralPath $requestPath -Raw | ConvertFrom-Json
            $fileName = [string] $request.pptxFileName
            $requestId = [string] $request.requestId
            $requestedAt = [DateTimeOffset]::MinValue

            if ([string]::IsNullOrWhiteSpace($fileName) -or
                [string]::IsNullOrWhiteSpace($requestId) -or
                -not [DateTimeOffset]::TryParse([string] $request.requestedAt, [ref] $requestedAt)) {
                Write-Log "Ignoring invalid request; id='$requestId'"
                Remove-Item -LiteralPath $requestPath -Force
                continue
            }

            if (([DateTimeOffset]::UtcNow - $requestedAt.ToUniversalTime()).TotalSeconds -ge 120) {
                Write-Log "Ignoring expired request $requestId"
                Remove-Item -LiteralPath $requestPath -Force
                continue
            }

            if ([IO.Path]::GetFileName($fileName) -ne $fileName -or
                [IO.Path]::GetExtension($fileName) -ine '.pptx') {
                Write-Log "Ignoring invalid PPTX filename in request $requestId"
                Remove-Item -LiteralPath $requestPath -Force
                continue
            }

            $pptxPath = Join-Path $projectPath $fileName
            if (-not (Test-Path -LiteralPath $pptxPath -PathType Leaf)) {
                Write-Log "PPTX not found for request ${requestId}: $pptxPath"
            }
            else {
                $lockPath = Join-Path $projectPath ("~$" + $fileName)
                if (Test-Path -LiteralPath $lockPath -PathType Leaf) {
                    Write-Log "PPTX is already open; consuming request $requestId"
                }
                else {
                    try {
                        Start-Process -FilePath $pptxPath -ErrorAction Stop | Out-Null
                        Write-Log "Opened $fileName for request $requestId"
                    }
                    catch {
                        Write-Log "Failed to open $fileName for request ${requestId}: $($_.Exception.Message)"
                    }
                }
            }

            Remove-Item -LiteralPath $requestPath -Force
        }
        catch {
            Write-Log "Failed to process request: $($_.Exception.Message)"
            if (Test-Path -LiteralPath $requestPath -PathType Leaf) {
                Remove-Item -LiteralPath $requestPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    Start-Sleep -Seconds 2
}
