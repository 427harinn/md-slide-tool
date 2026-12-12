$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$LauncherPath = Join-Path $Root "launch-md-slide-tool.ps1"
$Source = Get-Content -LiteralPath $LauncherPath -Raw
$Tokens = $null
$ParseErrors = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseInput($Source, [ref]$Tokens, [ref]$ParseErrors)
if ($ParseErrors.Count) {
    $ParseErrors | Format-List | Out-String | Write-Error
}
$Function = $Ast.Find({
    param($Node)
    $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq "Test-McpInitializeResponse"
}, $true)
if (-not $Function) { throw "Test-McpInitializeResponse was not found in the launcher." }
Invoke-Expression $Function.Extent.Text

$MatchingJson = '{"jsonrpc":"2.0","id":1,"result":{"serverInfo":{"name":"md-slide-tool","version":"1.0"}}}'
$MatchingSse = "event: message`ndata: $MatchingJson`n`n"
$OtherServer = '{"jsonrpc":"2.0","id":1,"result":{"serverInfo":{"name":"unrelated-mcp","version":"1.0"}}}'

if (-not (Test-McpInitializeResponse $MatchingJson)) { throw "Matching JSON response was rejected." }
if (-not (Test-McpInitializeResponse $MatchingSse)) { throw "Matching SSE response was rejected." }
if (Test-McpInitializeResponse $OtherServer) { throw "An unrelated MCP server was accepted." }
if (Test-McpInitializeResponse "not json") { throw "Malformed MCP response was accepted." }
Write-Output "Launcher parser and MCP identity checks: PASS (4 cases)"
