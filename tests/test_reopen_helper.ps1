$ErrorActionPreference = 'Stop'

$helperPath = (Resolve-Path (Join-Path $PSScriptRoot '..\scripts\host\reopen-powerpoint.ps1')).Path
$tempRoot = Join-Path $env:TEMP ('md-slide-tool-reopen-helper-test-' + [Guid]::NewGuid().ToString('N'))
$projectPath = Join-Path $tempRoot 'project'
$statePath = Join-Path $projectPath '.md-slide-tool'
$markerPath = Join-Path $tempRoot 'opened.txt'
$job = $null

New-Item -ItemType Directory -Path $statePath -Force | Out-Null
try {
    $pptxPath = Join-Path $projectPath 'deck.pptx'
    [IO.File]::WriteAllText($pptxPath, 'fixture')
    $now = [DateTimeOffset]::UtcNow.ToString('o')
    $request = [ordered]@{
        pptxFileName = 'deck.pptx'
        requestId = 'test-request'
        requestedAt = $now
    }
    $approval = [ordered]@{
        pptxFileName = 'deck.pptx'
        promptRequestId = 'origin-qmd-prompt'
        reason = 'qmd_changed'
        approvedAt = $now
    }
    [IO.File]::WriteAllText(
        (Join-Path $statePath 'reopen-request.json'),
        (ConvertTo-Json -InputObject $request -Compress))
    [IO.File]::WriteAllText(
        (Join-Path $statePath 'reopen-approved.json'),
        (ConvertTo-Json -InputObject $approval -Compress))

    $job = Start-Job -ScriptBlock {
        param($Helper, $Project, $Marker)
        $global:MockOpenedMarker = $Marker
        function Start-Process {
            param(
                [string] $FilePath,
                [System.Management.Automation.ActionPreference] $ErrorAction
            )
            [IO.File]::WriteAllText($global:MockOpenedMarker, $FilePath)
        }
        . $Helper $Project
    } -ArgumentList $helperPath, $projectPath, $markerPath

    $requestPath = Join-Path $statePath 'reopen-request.json'
    $approvalPath = Join-Path $statePath 'reopen-approved.json'
    $deadline = [DateTimeOffset]::UtcNow.AddSeconds(15)
    while ([DateTimeOffset]::UtcNow -lt $deadline -and
        ((Test-Path -LiteralPath $markerPath) -eq $false -or
         (Test-Path -LiteralPath $requestPath) -or
         (Test-Path -LiteralPath $approvalPath))) {
        Start-Sleep -Milliseconds 200
    }

    $logs = Receive-Job -Job $job -Keep -ErrorAction SilentlyContinue | Out-String
    if (-not (Test-Path -LiteralPath $markerPath)) {
        throw "Helper did not invoke the mocked Start-Process. Logs: $logs"
    }
    if (([IO.File]::ReadAllText($markerPath)) -ne $pptxPath) {
        throw 'Helper attempted to open a different presentation.'
    }
    if (Test-Path -LiteralPath $requestPath) {
        throw "Helper did not consume reopen-request.json. Logs: $logs"
    }
    if (Test-Path -LiteralPath $approvalPath) {
        throw "Helper did not consume reopen-approved.json. Logs: $logs"
    }
    if ($logs -notmatch 'via prompt approval') {
        throw "Helper did not use the approved no-dialog path. Logs: $logs"
    }

    Write-Output 'PASS: approved reopen opened the paired PPTX without a confirmation dialog and consumed both state files.'
}
finally {
    if ($job) {
        Stop-Job -Job $job -ErrorAction SilentlyContinue
        Remove-Job -Job $job -Force -ErrorAction SilentlyContinue
    }
    $resolvedTempRoot = [IO.Path]::GetFullPath($tempRoot)
    $resolvedSystemTemp = [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') + '\'
    if ($resolvedTempRoot.StartsWith($resolvedSystemTemp, [StringComparison]::OrdinalIgnoreCase) -and
        (Test-Path -LiteralPath $resolvedTempRoot)) {
        Remove-Item -LiteralPath $resolvedTempRoot -Recurse -Force
    }
}
