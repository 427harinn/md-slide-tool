$ErrorActionPreference = "Stop"
$Project = Join-Path $PSScriptRoot "MdSlideTool.Launcher\MdSlideTool.Launcher.csproj"
dotnet publish $Project -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:PublishTrimmed=false `
    -p:DebugType=None `
    -p:DebugSymbols=false
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
Write-Output "Published launcher: $(Join-Path $PSScriptRoot 'MdSlideTool.Launcher\bin\Release\net10.0-windows\win-x64\publish\MdSlideTool.Launcher.exe')"
