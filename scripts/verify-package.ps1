param([Parameter(Mandatory)][string]$Zip, [Parameter(Mandatory)][string]$Destination, [string]$Checksum = '')
$ErrorActionPreference = 'Stop'
# Relative paths resolve against the caller's PowerShell location, not the process start directory.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
$archive = [IO.Path]::GetFullPath($Zip, $callerLocation)
$target = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($Destination, $callerLocation))
if ($Checksum) { $Checksum = [IO.Path]::GetFullPath($Checksum, $callerLocation) } else { $Checksum = $archive + '.sha256' }
if (Test-Path -LiteralPath $target) { throw 'Extraction destination must be absent.' }
$line = (Get-Content -LiteralPath $Checksum -Raw).Trim()
if ($line -notmatch '^([a-fA-F0-9]{64})  (.+)$') { throw 'Expected SHA256 checksum with filename.' }
$expected = $Matches[1]
if ($Matches[2] -ne [IO.Path]::GetFileName($archive)) { throw 'Checksum filename does not match package.' }
if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -ne $expected) { throw 'Package SHA256 mismatch.' }
Expand-Archive -LiteralPath $archive -DestinationPath $target
foreach ($entry in Get-Content -LiteralPath (Join-Path $target 'SHA256SUMS')) {
    if ($entry -notmatch '^([a-f0-9]{64})  (.+)$') { throw 'Invalid file manifest.' }
    $file = [IO.Path]::GetFullPath((Join-Path $target $Matches[2])); $fileHash = $Matches[1]
    if (-not $file.StartsWith($target + [IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase)) { throw 'Invalid manifest path.' }
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $fileHash) { throw 'Extracted file mismatch.' }
}
if (Get-ChildItem -LiteralPath $target -Recurse -Filter 'folira-verify*') { throw 'The package must not contain the verification tool.' }
$exe = Join-Path $target 'folira.exe'
$config = Get-Content -LiteralPath (Join-Path $target 'folira.runtimeconfig.json') -Raw | ConvertFrom-Json
if (-not $config.runtimeOptions.includedFrameworks) { throw 'Expected a self-contained runtime configuration.' }
if (-not (Test-Path -LiteralPath (Join-Path $target 'coreclr.dll'))) { throw 'Bundled runtime is missing.' }
& $exe version
if ($LASTEXITCODE) { throw 'Extracted application version command failed.' }
& $exe doctor --report (Join-Path $target 'local-doctor.json')
if ($LASTEXITCODE) { throw 'Extracted application doctor failed.' }
Write-Host 'Verified checksum, all manifest hashes, bundled runtime and extracted app startup on this host. This is not clean-host validation.'
