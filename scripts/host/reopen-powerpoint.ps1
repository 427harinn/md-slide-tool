param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string] $ProjectFolder
)

$ErrorActionPreference = 'Stop'
$script:inputPath = (Resolve-Path -LiteralPath $ProjectFolder).Path
$script:singleProjectMode = Test-Path -LiteralPath (Join-Path $script:inputPath '.md-slide-tool') -PathType Container
$script:processedRequests = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$script:processingRequests = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

function Set-ProjectContext([string] $Path) {
    try {
        $script:projectPath = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).Path
    }
    catch {
        if (Get-Command Write-Log -ErrorAction SilentlyContinue) {
            [void] (Write-Log "Deck disappeared before processing: $Path")
        }
        return $false
    }
    $script:stateFolder = Join-Path $script:projectPath '.md-slide-tool'
    $script:promptPath = Join-Path $script:stateFolder 'reopen-prompt.json'
    $script:requestPath = Join-Path $script:stateFolder 'reopen-request.json'
    $script:approvedPath = Join-Path $script:stateFolder 'reopen-approved.json'
    return $true
}

function Get-RequestKey([string] $Path, [string] $RequestId) {
    return ([IO.Path]::GetFullPath($Path) + '|' + $RequestId)
}

if ($script:singleProjectMode) {
    [void] (Set-ProjectContext $script:inputPath)
}

function Write-Log([string] $Message) {
    $timestamp = [DateTimeOffset]::Now.ToString('o')
    Write-Output "$timestamp $Message"
}

function Remove-StateFile([string] $Path) {
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        Remove-Item -LiteralPath $Path -Force
    }
}

function Read-JsonFile([string] $Path) {
    return (Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json)
}

function Write-Approved([string] $FileName, [string] $PromptRequestId, [string] $Reason) {
    $approval = [ordered]@{
        pptxFileName = $FileName
        promptRequestId = $PromptRequestId
        reason = $Reason
        approvedAt = [DateTimeOffset]::UtcNow.ToString('o')
    }
    $tempPath = Join-Path $stateFolder ('.reopen-approved-' + [Guid]::NewGuid().ToString('N') + '.tmp')
    $json = ConvertTo-Json -InputObject $approval -Compress
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    try {
        [IO.File]::WriteAllText($tempPath, $json + "`n", $utf8Bom)
        if (Test-Path -LiteralPath $approvedPath -PathType Leaf) {
            Remove-Item -LiteralPath $approvedPath -Force
        }
        Move-Item -LiteralPath $tempPath -Destination $approvedPath -Force
    }
    finally {
        if (Test-Path -LiteralPath $tempPath -PathType Leaf) {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Remove-Approval([string] $PromptRequestId) {
    try {
        $approval = Read-JsonFile $approvedPath
        if ([string] $approval.promptRequestId -eq $PromptRequestId) {
            Remove-StateFile $approvedPath
        }
    }
    catch {
        Write-Log "Could not remove approval for prompt ${PromptRequestId}: $($_.Exception.Message)"
    }
}

function Get-ValidatedTime([object] $Value, [ref] $Parsed) {
    return [DateTimeOffset]::TryParse([string] $Value, [ref] $Parsed.Value)
}

function Get-MatchingPresentation([object] $Application, [string] $TargetPath) {
    $expectedPath = [IO.Path]::GetFullPath($TargetPath)
    foreach ($presentation in $Application.Presentations) {
        try {
            $fullName = [string] $presentation.FullName
            if (-not [string]::IsNullOrWhiteSpace($fullName) -and
                [StringComparer]::OrdinalIgnoreCase.Equals([IO.Path]::GetFullPath($fullName), $expectedPath)) {
                return $presentation
            }
        }
        catch {
            # Ignore presentations that disappear while enumerating the COM collection.
        }
    }
    return $null
}

if ($script:singleProjectMode) { Write-Log "Watching $script:stateFolder" }
else { Write-Log "Watching repository $script:inputPath" }

while ($true) {
    if ($script:singleProjectMode) {
        $projectFolders = @($script:inputPath)
    }
    else {
        $projectFolders = @(Get-ChildItem -LiteralPath $script:inputPath -Directory -Filter '.md-slide-tool' -Recurse -Force -ErrorAction SilentlyContinue |
            ForEach-Object { $_.Parent.FullName } | Sort-Object -Unique)
    }
    foreach ($candidateProject in $projectFolders) {
        if (-not (Set-ProjectContext $candidateProject)) { continue }
    if (Test-Path -LiteralPath $approvedPath -PathType Leaf) {
        try {
            $approval = Read-JsonFile $approvedPath
            $approvedAt = [DateTimeOffset]::MinValue
            if ([string]::IsNullOrWhiteSpace([string] $approval.pptxFileName) -or
                [string]::IsNullOrWhiteSpace([string] $approval.promptRequestId) -or
                -not [DateTimeOffset]::TryParse([string] $approval.approvedAt, [ref] $approvedAt)) {
                Write-Log 'Removing invalid approval file'
                Remove-StateFile $approvedPath
            }
            elseif (([DateTimeOffset]::UtcNow - $approvedAt.ToUniversalTime()).TotalSeconds -ge 300) {
                Write-Log "Removing expired approval for $($approval.pptxFileName)"
                Remove-StateFile $approvedPath
            }
        }
        catch {
            Write-Log "Failed to inspect approval file: $($_.Exception.Message)"
            if (Test-Path -LiteralPath $approvedPath -PathType Leaf) {
                Remove-Item -LiteralPath $approvedPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    if (Test-Path -LiteralPath $promptPath -PathType Leaf) {
        $prompt = $null
        $requestKey = $null
        $consumePrompt = $true
        try {
            $prompt = Read-JsonFile $promptPath
            $fileName = [string] $prompt.pptxFileName
            $requestId = [string] $prompt.requestId
            $requestKey = Get-RequestKey $promptPath $requestId
            $requestedAt = [DateTimeOffset]::MinValue
            if ([string]::IsNullOrWhiteSpace($fileName) -or
                [string]::IsNullOrWhiteSpace($requestId) -or
                -not [DateTimeOffset]::TryParse([string] $prompt.requestedAt, [ref] $requestedAt) -or
                [IO.Path]::GetFileName($fileName) -ne $fileName -or
                [IO.Path]::GetExtension($fileName) -ine '.pptx') {
                Write-Log "Ignoring invalid prompt; id='$requestId'"
            }
            elseif (([DateTimeOffset]::UtcNow - $requestedAt.ToUniversalTime()).TotalSeconds -ge 120) {
                Write-Log "Ignoring expired prompt $requestId"
            }
            else {
                if ($script:processedRequests.Contains($requestKey) -or $script:processingRequests.Contains($requestKey)) {
                    Write-Log "Already processed prompt $requestId; consuming duplicate"
                    Remove-StateFile $promptPath
                    continue
                }
                [void] $script:processingRequests.Add($requestKey)
                $lockPath = Join-Path $projectPath ("~$" + $fileName)
                if (-not (Test-Path -LiteralPath $lockPath -PathType Leaf)) {
                    Write-Log "PowerPoint already closed; consuming prompt $requestId"
                }
                else {
                    $shell = New-Object -ComObject WScript.Shell
                    if ([string] $prompt.reason -eq 'conflict_resolved') {
                        $message = '競合の解決結果を反映するため、PowerPoint を保存して閉じますか？（反映後に開き直します）'
                    }
                    else {
                        $message = "'$fileName' は PowerPoint で開かれています。PowerPoint を保存して閉じ、QMD の変更を反映して開き直しますか？"
                    }
                    $confirmation = $shell.Popup($message, 60, 'PowerPoint', 4132)
                    if ($confirmation -eq 6) {
                        try {
                            $application = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
                            $targetPath = [IO.Path]::GetFullPath((Join-Path $projectPath $fileName))
                            $presentation = Get-MatchingPresentation $application $targetPath
                            if ($null -eq $presentation) {
                                throw "Presentation not found: $fileName"
                            }
                            $presentation.Save()
                            Write-Approved $fileName $requestId ([string] $prompt.reason)
                            $presentation.Close()
                            Write-Log "Saved and closed $fileName for prompt $requestId"
                        }
                        catch {
                            Remove-Approval $requestId
                            Write-Log "Failed to save and close $fileName for prompt ${requestId}: $($_.Exception.Message)"
                        }
                    }
                    elseif ($confirmation -eq 7) {
                        Write-Log "Declined by user; consuming prompt $requestId"
                    }
                    elseif ($confirmation -eq -1) {
                        Write-Log "Confirmation timed out; consuming prompt $requestId"
                    }
                    else {
                        Write-Log "Unexpected confirmation result '$confirmation'; consuming prompt $requestId"
                    }
                }
            }
            Remove-StateFile $promptPath
            if ($requestKey) {
                [void] $script:processingRequests.Remove($requestKey)
                [void] $script:processedRequests.Add($requestKey)
            }
        }
        catch {
            Write-Log "Failed to process prompt: $($_.Exception.Message)"
            if ($requestKey) {
                [void] $script:processingRequests.Remove($requestKey)
                [void] $script:processedRequests.Add($requestKey)
            }
            if (Test-Path -LiteralPath $promptPath -PathType Leaf) {
                Remove-Item -LiteralPath $promptPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    if (Test-Path -LiteralPath $requestPath -PathType Leaf) {
        $requestKey = $null
        try {
            $request = Read-JsonFile $requestPath
            $fileName = [string] $request.pptxFileName
            $requestId = [string] $request.requestId
            $requestKey = Get-RequestKey $requestPath $requestId
            $requestedAt = [DateTimeOffset]::MinValue

            if ([string]::IsNullOrWhiteSpace($fileName) -or
                [string]::IsNullOrWhiteSpace($requestId) -or
                -not [DateTimeOffset]::TryParse([string] $request.requestedAt, [ref] $requestedAt)) {
                Write-Log "Ignoring invalid request; id='$requestId'"
                Remove-StateFile $requestPath
                continue
            }

            if (([DateTimeOffset]::UtcNow - $requestedAt.ToUniversalTime()).TotalSeconds -ge 120) {
                Write-Log "Ignoring expired request $requestId"
                Remove-StateFile $requestPath
                continue
            }

            if ($script:processedRequests.Contains($requestKey) -or $script:processingRequests.Contains($requestKey)) {
                Write-Log "Already processed request $requestId; consuming duplicate"
                Remove-StateFile $requestPath
                continue
            }
            [void] $script:processingRequests.Add($requestKey)

            if ([IO.Path]::GetFileName($fileName) -ne $fileName -or
                [IO.Path]::GetExtension($fileName) -ine '.pptx') {
                Write-Log "Ignoring invalid PPTX filename in request $requestId"
                Remove-StateFile $requestPath
                [void] $script:processingRequests.Remove($requestKey)
                [void] $script:processedRequests.Add($requestKey)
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
                    if ($request.autoOpen -eq $true) {
                        try {
                            Start-Process -FilePath $pptxPath -ErrorAction Stop | Out-Null
                            Write-Log "Auto-opened $fileName for request $requestId"
                        }
                        catch {
                            Write-Log "Failed to auto-open $fileName for request ${requestId}: $($_.Exception.Message)"
                        }
                        Remove-StateFile $requestPath
                        [void] $script:processingRequests.Remove($requestKey)
                        [void] $script:processedRequests.Add($requestKey)
                        continue
                    }

                    $approval = $null
                    if (Test-Path -LiteralPath $approvedPath -PathType Leaf) {
                        try {
                            $candidate = Read-JsonFile $approvedPath
                            $approvedAt = [DateTimeOffset]::MinValue
                            if ([string] $candidate.pptxFileName -eq $fileName -and
                                [DateTimeOffset]::TryParse([string] $candidate.approvedAt, [ref] $approvedAt) -and
                                ([DateTimeOffset]::UtcNow - $approvedAt.ToUniversalTime()).TotalSeconds -lt 300) {
                                $approval = $candidate
                            }
                            elseif ([DateTimeOffset]::TryParse([string] $candidate.approvedAt, [ref] $approvedAt) -and
                                    ([DateTimeOffset]::UtcNow - $approvedAt.ToUniversalTime()).TotalSeconds -ge 300) {
                                Write-Log "Removing expired approval for $($candidate.pptxFileName)"
                                Remove-StateFile $approvedPath
                            }
                        }
                        catch {
                            Write-Log "Failed to read approval for request ${requestId}: $($_.Exception.Message)"
                        }
                    }

                    if ($null -ne $approval) {
                        try {
                            Start-Process -FilePath $pptxPath -ErrorAction Stop | Out-Null
                            Write-Log "Opened $fileName for request $requestId via prompt approval $($approval.promptRequestId)"
                        }
                        catch {
                            Write-Log "Failed to open $fileName for request ${requestId}: $($_.Exception.Message)"
                        }
                        Remove-StateFile $requestPath
                        Remove-StateFile $approvedPath
                        [void] $script:processingRequests.Remove($requestKey)
                        [void] $script:processedRequests.Add($requestKey)
                        continue
                    }

                    $shell = New-Object -ComObject WScript.Shell
                    $message = "同期が完了しました。PowerPoint で '$fileName' を開き直しますか？"
                    $confirmation = $shell.Popup($message, 60, 'PowerPoint', 4132)
                    if ($confirmation -eq 6) {
                        try {
                            Start-Process -FilePath $pptxPath -ErrorAction Stop | Out-Null
                            Write-Log "Opened $fileName for request $requestId"
                        }
                        catch {
                            Write-Log "Failed to open $fileName for request ${requestId}: $($_.Exception.Message)"
                        }
                    }
                    elseif ($confirmation -eq 7) {
                        Write-Log "Declined by user; consuming request $requestId"
                    }
                    elseif ($confirmation -eq -1) {
                        Write-Log "Confirmation timed out; consuming request $requestId"
                    }
                    else {
                        Write-Log "Unexpected confirmation result '$confirmation'; consuming request $requestId"
                    }
                }
            }

            Remove-StateFile $requestPath
            [void] $script:processingRequests.Remove($requestKey)
            [void] $script:processedRequests.Add($requestKey)
        }
        catch {
            Write-Log "Failed to process request: $($_.Exception.Message)"
            if ($requestKey) {
                [void] $script:processingRequests.Remove($requestKey)
                [void] $script:processedRequests.Add($requestKey)
            }
            if (Test-Path -LiteralPath $requestPath -PathType Leaf) {
                Remove-Item -LiteralPath $requestPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    }
    Start-Sleep -Milliseconds 500
}
