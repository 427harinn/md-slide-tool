param(
    [Parameter(Mandatory = $true)]
    [string]$QmdPath
)

$ErrorActionPreference = "Stop"
$RepositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$ResolvedQmdPath = (Resolve-Path -LiteralPath $QmdPath).Path
$RepositoryPrefix = $RepositoryRoot.TrimEnd([System.IO.Path]::DirectorySeparatorChar, [System.IO.Path]::AltDirectorySeparatorChar) + [System.IO.Path]::DirectorySeparatorChar

if (-not $ResolvedQmdPath.StartsWith($RepositoryPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "The QMD file must be inside this repository: $ResolvedQmdPath"
}
$RelativeQmdPath = $ResolvedQmdPath.Substring($RepositoryPrefix.Length)
if ([System.IO.Path]::GetExtension($ResolvedQmdPath) -ine ".qmd") {
    throw "The active file must be a .qmd file: $ResolvedQmdPath"
}

$Docker = Get-Command "docker.exe" -ErrorAction SilentlyContinue
if (-not $Docker) {
    $Docker = Get-Command "docker" -ErrorAction SilentlyContinue
}
if (-not $Docker) {
    throw "Docker Desktop was not found. Start it with launch-md-slide-tool.cmd, then run this task again."
}

& $Docker.Source info *> $null
if ($LASTEXITCODE -ne 0) {
    throw "Docker Engine is not running. Start it with launch-md-slide-tool.cmd, then run this task again."
}

$Image = "md-slide-tool:local"
$RepositoryForDocker = $RepositoryRoot.Replace("\", "/")
& $Docker.Source build --tag $Image --file (Join-Path $RepositoryRoot "Dockerfile") $RepositoryRoot
if ($LASTEXITCODE -ne 0) {
    throw "Could not build the md-slide-tool Docker image. See the Docker output above."
}

$ContainerQmdPath = "/work/" + $RelativeQmdPath.Replace("\", "/")
& $Docker.Source run --rm --mount "type=bind,source=$RepositoryForDocker,target=/work" --workdir /work $Image python3 /work/scripts/m3_entry.py render $ContainerQmdPath
if ($LASTEXITCODE -ne 0) {
    throw "QMD render failed. The generated presentation was not opened."
}

$PptxPath = [System.IO.Path]::ChangeExtension($ResolvedQmdPath, ".pptx")
if (-not (Test-Path -LiteralPath $PptxPath -PathType Leaf)) {
    throw "Render completed, but the expected PowerPoint file was not found: $PptxPath"
}

$PowerPointCandidates = @()
$PowerPointCommand = Get-Command "POWERPNT.EXE" -ErrorAction SilentlyContinue
if ($PowerPointCommand) { $PowerPointCandidates += $PowerPointCommand.Source }
foreach ($Key in @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
    "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"
)) {
    try {
        $RegisteredPath = (Get-Item -LiteralPath $Key -ErrorAction Stop).GetValue("")
        if ($RegisteredPath) { $PowerPointCandidates += $RegisteredPath }
    } catch {
        # PowerPoint may be installed through an unregistered Office path.
    }
}
foreach ($ProgramFilesDirectory in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
    if (-not $ProgramFilesDirectory) { continue }
    $PowerPointCandidates += Join-Path $ProgramFilesDirectory "Microsoft Office\root\Office16\POWERPNT.EXE"
    $PowerPointCandidates += Join-Path $ProgramFilesDirectory "Microsoft Office\Office16\POWERPNT.EXE"
}
$PowerPointPath = $PowerPointCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1
if (-not $PowerPointPath) {
    throw "The presentation was created at $PptxPath, but Microsoft PowerPoint was not found. Open the file after installing PowerPoint."
}

Start-Process -FilePath $PowerPointPath -ArgumentList ('"{0}"' -f $PptxPath) | Out-Null
Write-Output "Opened in PowerPoint: $PptxPath"
