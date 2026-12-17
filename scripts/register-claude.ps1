#requires -Version 7.0
[CmdletBinding(SupportsShouldProcess, ConfirmImpact='Low')]
param(
    [string]$Executable = (Join-Path (Split-Path -Parent $PSScriptRoot) 'folira.exe'),
    [ValidateSet('user','project','local')][string]$Scope = 'user',
    [ValidateSet('local','restricted')][string]$Access = 'local',
    [string[]]$Allow = @(),
    [string[]]$Deny = @(),
    [string[]]$Root = @(),
    [ValidateRange(1, [long]::MaxValue)][long]$MaxSourceBytes,
    [ValidateSet('dogfood','strict')][string]$ReportPrivacy,
    [switch]$NoReports,
    [ValidateSet('read','write','native','render','support')][string[]]$Toolsets,
    [string]$ProjectDirectory,
    [string]$ClaudeExecutable
)
$ErrorActionPreference = 'Stop'
if (-not [IO.Path]::IsPathFullyQualified($Executable) -or -not (Test-Path -LiteralPath $Executable -PathType Leaf)) { throw 'Executable must name an existing absolute folira.exe path.' }
$Executable = [IO.Path]::GetFullPath($Executable)
if ($Scope -ne 'user' -and -not $ProjectDirectory) { throw 'ProjectDirectory is required for project/local scope.' }
if ($ProjectDirectory -and (-not [IO.Path]::IsPathFullyQualified($ProjectDirectory) -or -not (Test-Path -LiteralPath $ProjectDirectory -PathType Container))) { throw 'ProjectDirectory must name an existing absolute directory.' }
$workDirectory = if ($ProjectDirectory) { [IO.Path]::GetFullPath($ProjectDirectory) } else { $PWD.Path }
if ($Root.Count) {
    if ($PSBoundParameters.ContainsKey('Access') -and $Access -eq 'local') { throw 'Root cannot be combined with explicit Access local.' }
    $Access = 'restricted'; $Allow = @($Allow) + @($Root)
} elseif ($Allow.Count -and -not $PSBoundParameters.ContainsKey('Access')) { $Access = 'restricted' }
if ($Access -eq 'local' -and $Allow.Count) { throw 'Access local cannot be combined with Allow; choose Access restricted.' }
if ($Access -eq 'restricted' -and -not $Allow.Count) { throw 'Restricted mode requires at least one Allow/Root directory.' }
$serverArgs = [Collections.Generic.List[string]]::new(); $serverArgs.Add('serve'); $serverArgs.Add('--access'); $serverArgs.Add($Access)
foreach ($rule in @(@{Flag='--allow';Values=$Allow}, @{Flag='--deny';Values=$Deny})) {
    foreach ($path in $rule.Values) {
        if (-not [IO.Path]::IsPathFullyQualified($path)) { throw 'Access rules require absolute local paths.' }
        $serverArgs.Add($rule.Flag); $serverArgs.Add($path)
    }
}
if ($PSBoundParameters.ContainsKey('MaxSourceBytes')) {
    $serverArgs.Add('--max-source-bytes')
    $serverArgs.Add($MaxSourceBytes.ToString([Globalization.CultureInfo]::InvariantCulture))
}
if ($NoReports) { $serverArgs.Add('--no-reports') }
if ($PSBoundParameters.ContainsKey('ReportPrivacy')) { $serverArgs.Add('--report-privacy'); $serverArgs.Add($ReportPrivacy) }
# Tool sets the server lists; omitted means all. folira.exe config below validates the value.
if ($PSBoundParameters.ContainsKey('Toolsets')) { $serverArgs.Add('--toolsets'); $serverArgs.Add(($Toolsets | Select-Object -Unique) -join ',') }
$config = [ordered]@{ type='stdio'; command=$Executable; args=$serverArgs.ToArray() }
$descriptor = [pscustomobject]@{ server='folira'; scope=$Scope; workingDirectory=$workDirectory; configuration=$config; lifecycle='one stdio process per client/session; user scope shares registration, not a server process' }
if (-not $PSCmdlet.ShouldProcess("Claude Code $Scope registration", 'Add or update only the folira MCP entry')) { $descriptor; return }
if ($env:CLAUDECODE -eq '1' -or $env:CLAUDE_CODE_CHILD_SESSION -eq '1') {
    throw 'Run this registration script from a standalone PowerShell terminal. Claude Code can refuse JSON sent through stdin inside its sessions.'
}
# Validate the same engine policy before any registration mutation; config never starts Office.
$policyArguments = @($serverArgs.ToArray() | Select-Object -Skip 1)
& $Executable config @policyArguments | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Folira rejected the server configuration; no MCP registration was changed.' }
if (-not $ClaudeExecutable) {
    $found = Get-Command claude.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) {
        $ClaudeExecutable = $found.Source
    } elseif ($env:LOCALAPPDATA) {
        $bundlePattern = Join-Path $env:LOCALAPPDATA 'Claude-Data\claude_*\claude-code\*'
        $bundles = foreach ($folder in Get-ChildItem -Path $bundlePattern -Directory -ErrorAction SilentlyContinue) {
            $version = $null
            if (-not [version]::TryParse($folder.Name, [ref]$version)) { continue }
            foreach ($candidate in Get-ChildItem -LiteralPath $folder.FullName -Filter claude.exe -File -Depth 1 -ErrorAction SilentlyContinue) {
                [pscustomobject]@{ Version = $version; Path = $candidate.FullName }
            }
        }
        $ClaudeExecutable = ($bundles | Sort-Object -Property @{ Expression = 'Version'; Descending = $true }, 'Path' | Select-Object -First 1).Path
    }
    if (-not $ClaudeExecutable) { throw 'Claude Code CLI was not found on PATH or in the Claude Desktop bundle. Supply its absolute path with -ClaudeExecutable.' }
}
if (-not [IO.Path]::IsPathFullyQualified($ClaudeExecutable) -or -not (Test-Path -LiteralPath $ClaudeExecutable -PathType Leaf)) { throw 'ClaudeExecutable must be an existing absolute executable path.' }
function Invoke-Claude([string[]]$Arguments, [string]$InputJson) {
    $start = [Diagnostics.ProcessStartInfo]::new(); $start.FileName=$ClaudeExecutable; $start.WorkingDirectory=$workDirectory
    $start.UseShellExecute=$false; $start.CreateNoWindow=$true; $start.RedirectStandardInput=$true; $start.RedirectStandardOutput=$true; $start.RedirectStandardError=$true
    $start.StandardInputEncoding=[Text.UTF8Encoding]::new($false)
    foreach ($argument in $Arguments) { $start.ArgumentList.Add($argument) }
    $process=[Diagnostics.Process]::new(); $process.StartInfo=$start
    try {
        if (-not $process.Start()) { throw 'Could not launch Claude CLI.' }
        $outTask=$process.StandardOutput.ReadToEndAsync(); $errTask=$process.StandardError.ReadToEndAsync()
        if ($InputJson) { $process.StandardInput.WriteLine($InputJson) }; $process.StandardInput.Close()
        if (-not $process.WaitForExit(60000)) { $process.Kill(); throw 'Claude registration command timed out; inspect the folira entry before retrying.' }
        $output=$outTask.GetAwaiter().GetResult(); $errorOutput=$errTask.GetAwaiter().GetResult()
        if ($process.ExitCode -ne 0) { throw "Claude registration command failed ($($process.ExitCode)): $($errorOutput.Trim()) $($output.Trim())" }
    } finally { $process.Dispose() }
}
# Read only the selected scope so rollback never exports or overwrites unrelated settings.
$configFile = if ($Scope -eq 'project') { Join-Path $workDirectory '.mcp.json' } elseif ($env:CLAUDE_CONFIG_DIR) { Join-Path $env:CLAUDE_CONFIG_DIR '.claude.json' } else { Join-Path $env:USERPROFILE '.claude.json' }
$previous = $null
if (Test-Path -LiteralPath $configFile -PathType Leaf) {
    $settings = Get-Content -LiteralPath $configFile -Raw | ConvertFrom-Json -AsHashtable
    $servers = if ($Scope -eq 'local') {
        $projectKey = @($settings.projects.Keys | Where-Object { $_ -and [IO.Path]::IsPathFullyQualified([string]$_) -and [IO.Path]::GetFullPath($_).TrimEnd('\','/') -ieq $workDirectory.TrimEnd('\','/') })
        if ($projectKey.Count -gt 1) { throw 'Ambiguous project entries; resolve them before registration.' }
        if ($projectKey.Count) { $settings.projects[$projectKey[0]].mcpServers }
    } else { $settings.mcpServers }
    if ($servers -and $servers.ContainsKey('folira')) { $previous = $servers.folira | ConvertTo-Json -Depth 32 -Compress }
}
if ($Scope -eq 'user') {
    $projectConfig = Join-Path $workDirectory '.mcp.json'
    if (Test-Path -LiteralPath $projectConfig -PathType Leaf) {
        try {
            $projectSettings = Get-Content -LiteralPath $projectConfig -Raw | ConvertFrom-Json -AsHashtable
            if ($projectSettings.mcpServers -and $projectSettings.mcpServers.ContainsKey('folira')) { Write-Warning 'A project Folira entry exists here and can override the user registration. Remove or update that older Folira entry explicitly; other MCP entries are preserved.' }
        } catch { Write-Warning 'Could not inspect project MCP settings for a shadowing Folira entry; user-scope registration does not alter that file.' }
    }
}
$newJson = $config | ConvertTo-Json -Depth 16 -Compress
if ($previous) { Invoke-Claude -Arguments @('mcp','remove','--scope',$Scope,'folira') -InputJson '' }
try { Invoke-Claude -Arguments @('mcp','add-json','--scope',$Scope,'folira','-') -InputJson $newJson }
catch {
    $failure = $_
    if ($previous) {
        try { Invoke-Claude -Arguments @('mcp','add-json','--scope',$Scope,'folira','-') -InputJson $previous }
        catch { throw "Registration failed and previous folira entry could not be restored. Inspect scope '$Scope'. Original: $failure Restore: $_" }
    }
    throw $failure
}
$descriptor
