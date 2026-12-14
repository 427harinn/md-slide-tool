param(
    [Parameter(Mandatory = $true)]
    [string]$TemplateId
)

$ErrorActionPreference = "Stop"
$RepositoryRoot = Split-Path -Parent $PSScriptRoot
$CliPath = Join-Path $RepositoryRoot "cli\slidegen.js"

if ($TemplateId -notmatch '^[a-z][a-z0-9_-]{0,62}$' -or $TemplateId -match '^(con|prn|aux|nul|com[1-9]|lpt[1-9])$') {
    Write-Error "Template ID must start with a lowercase letter and contain only lowercase letters, digits, _ or - (max 63 characters)."
    exit 1
}

$TemplateDirectory = Join-Path $RepositoryRoot (Join-Path "mcp\templates" $TemplateId)
$PptxPath = Join-Path $TemplateDirectory "template.pptx"

if (-not (Test-Path -LiteralPath $CliPath -PathType Leaf)) {
    Write-Error "slidegen CLI was not found at $CliPath."
    exit 1
}

$Node = Get-Command "node.exe" -ErrorAction SilentlyContinue
if (-not $Node) {
    $Node = Get-Command "node" -ErrorAction SilentlyContinue
}
if (-not $Node) {
    Write-Error "Node.js was not found. Install Node.js and run npm install in this repository."
    exit 1
}

& $Node.Source $CliPath "template" "new" $TemplateId
$CliExitCode = $LASTEXITCODE
if ($CliExitCode -ne 0) {
    exit $CliExitCode
}

if (-not (Test-Path -LiteralPath $PptxPath -PathType Leaf)) {
    Write-Error "Template creation reported success, but template.pptx was not found at $PptxPath."
    exit 1
}

$PowerPointCandidates = @()
$PowerPointCommand = Get-Command "POWERPNT.EXE" -ErrorAction SilentlyContinue
if ($PowerPointCommand) {
    $PowerPointCandidates += $PowerPointCommand.Source
}

$AppPathKeys = @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
    "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"
)
foreach ($Key in $AppPathKeys) {
    try {
        $RegisteredPath = (Get-Item -LiteralPath $Key -ErrorAction Stop).GetValue("")
        if ($RegisteredPath) { $PowerPointCandidates += $RegisteredPath }
    } catch {
        # An unregistered Office path is expected on systems without that installation type.
    }
}

foreach ($ProgramFilesDirectory in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
    if (-not $ProgramFilesDirectory) { continue }
    $PowerPointCandidates += Join-Path $ProgramFilesDirectory "Microsoft Office\root\Office16\POWERPNT.EXE"
    $PowerPointCandidates += Join-Path $ProgramFilesDirectory "Microsoft Office\Office16\POWERPNT.EXE"
}

$PowerPointPath = $PowerPointCandidates |
    Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } |
    Select-Object -First 1
if (-not $PowerPointPath) {
    Write-Error "Template created at $PptxPath, but Microsoft PowerPoint was not found. Install PowerPoint, then open the template.pptx file."
    exit 1
}

try {
    Start-Process -FilePath $PowerPointPath -ArgumentList ('"{0}"' -f $PptxPath) | Out-Null
} catch {
    Write-Error "Template created at $PptxPath, but PowerPoint could not be opened: $($_.Exception.Message)"
    exit 1
}
Write-Output "Opened in PowerPoint: $PptxPath"
