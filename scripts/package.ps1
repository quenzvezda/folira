param([string]$Output = '', [string]$Zip = '', [string]$FromBuild = '', [switch]$Force, [switch]$AllowDirty)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
# Relative -Zip/-Output/-FromBuild values (and their defaults) resolve against the caller's
# PowerShell location, captured before moving to the repository.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath

# Checks an existing build.ps1 product output before it is packaged as is: SHA256SUMS must list
# exactly the files present (besides itself) with matching hashes, so anything a verification run
# changed or added is refused, and the manifest must describe the checked-out commit.
function Assert-BuildOutput([string]$Directory, [string]$Head, [bool]$RelaxSource) {
    if (-not (Test-Path -LiteralPath $Directory -PathType Container)) { throw "Build output not found: $Directory" }
    $all = @(Get-ChildItem -LiteralPath $Directory -Recurse -Force)
    if (@($all | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }).Count) { throw 'Build output contains a reparse point; refusing to package it.' }
    if (@($all | Where-Object Name -Like 'folira-verify*').Count) { throw 'The distribution output must not contain the verification tool.' }
    $sumsPath = Join-Path $Directory 'SHA256SUMS'
    if (-not (Test-Path -LiteralPath $sumsPath -PathType Leaf)) { throw 'Build output has no SHA256SUMS.' }
    $listed = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in Get-Content -LiteralPath $sumsPath) {
        if ($entry -notmatch '^([a-f0-9]{64})  (.+)$') { throw "Invalid SHA256SUMS line: $entry" }
        $relative = $Matches[2]
        if ($relative -eq 'SHA256SUMS' -or [IO.Path]::IsPathRooted($relative) -or $relative.Split('/') -contains '..') { throw "Invalid SHA256SUMS path: $relative" }
        if ($listed.ContainsKey($relative)) { throw "Duplicate SHA256SUMS path: $relative" }
        $listed[$relative] = $Matches[1]
    }
    $present = @($all | Where-Object { -not $_.PSIsContainer } | ForEach-Object { [IO.Path]::GetRelativePath($Directory, $_.FullName).Replace('\','/') } | Where-Object { $_ -ne 'SHA256SUMS' })
    $unlisted = @($present | Where-Object { -not $listed.ContainsKey($_) })
    if ($unlisted.Count) { throw "Build output has files not listed in SHA256SUMS: $($unlisted -join ', ')" }
    if ($present.Count -ne $listed.Count) { throw 'SHA256SUMS lists files that are missing from the build output.' }
    foreach ($relative in $listed.Keys) {
        $hash = (Get-FileHash -LiteralPath (Join-Path $Directory $relative) -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($hash -ne $listed[$relative]) { throw "Build output file changed after the build: $relative" }
    }
    $manifest = Get-Content -LiteralPath (Join-Path $Directory 'build-manifest.json') -Raw | ConvertFrom-Json
    if ($manifest.product -ne 'Folira MCP' -or $manifest.runtimeIdentifier -ne 'win-x64' -or $manifest.selfContained -ne $true) { throw 'build-manifest.json does not describe a self-contained win-x64 Folira build.' }
    if (-not $manifest.version) { throw 'build-manifest.json has no version.' }
    if (-not $RelaxSource) {
        if ($manifest.sourceDirty -ne $false) { throw 'The build was made from a dirty tree. Package a build of a clean commit, or use explicit -AllowDirty for an experimental local package.' }
        if ($manifest.sourceCommit -ne $Head) { throw "The build was made from $($manifest.sourceCommit), not the checked-out commit $Head." }
    }
    return $manifest
}

Push-Location $repo
try {
    if ($FromBuild -and $Output) { throw '-FromBuild packages an existing build; do not combine it with -Output.' }
    $sourceStatus = @(git status --porcelain --untracked-files=all)
    if ($LASTEXITCODE) { throw 'Cannot establish source status' }
    if ($sourceStatus.Count -gt 0 -and -not $AllowDirty) { throw 'Distribution requires a clean committed tree. Commit reviewed changes first, or use explicit -AllowDirty for an experimental local package.' }
    [xml]$project = Get-Content src/Folira/Folira.csproj
    $version = [string]$project.Project.PropertyGroup.Version
    if ($FromBuild) {
        $FromBuild = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($FromBuild, $callerLocation))
        $head = (git rev-parse HEAD).Trim()
        if ($LASTEXITCODE) { throw 'Cannot establish source commit' }
        $manifest = Assert-BuildOutput $FromBuild $head ([bool]$AllowDirty)
        if (-not $AllowDirty -and $manifest.version -ne $version) { throw "build-manifest.json version $($manifest.version) differs from Folira.csproj $version." }
        # The archive is named after the version that was built.
        $version = [string]$manifest.version
    }
    if (-not $Zip) { $Zip = "artifacts/folira-$version-win-x64.zip" }
    $archive = [IO.Path]::GetFullPath($Zip, $callerLocation)
    $hashFile = $archive + '.sha256'
    if (((Test-Path -LiteralPath $archive) -or (Test-Path -LiteralPath $hashFile)) -and -not $Force) { throw 'Package or checksum already exists; use a new destination or explicit -Force.' }
    if ($FromBuild) {
        $Output = $FromBuild
    } else {
        if (-not $Output) { $Output = 'artifacts/publish/package-' + [guid]::NewGuid().ToString('N') }
        $Output = [IO.Path]::GetFullPath($Output, $callerLocation)
        # The distribution contains the product only; the verification tool is never packaged.
        & (Join-Path $PSScriptRoot 'build.ps1') -Output $Output -ProductOnly
    }
    $stage = Join-Path (Split-Path -Parent $archive) ([IO.Path]::GetFileNameWithoutExtension($archive) + '.' + [guid]::NewGuid().ToString('N') + '.zip')
    New-Item -ItemType Directory -Force (Split-Path -Parent $archive) | Out-Null
    try {
        Compress-Archive -Path (Join-Path $Output '*') -DestinationPath $stage
        if ($FromBuild) {
            # The archive must hold exactly the checked files: SHA256SUMS and everything it lists.
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $zipFile = [IO.Compression.ZipFile]::OpenRead($stage)
            try { $entries = @($zipFile.Entries | Where-Object { $_.Name } | ForEach-Object { $_.FullName.Replace('\','/') } | Sort-Object) } finally { $zipFile.Dispose() }
            $expected = @(@('SHA256SUMS') + @(Get-Content -LiteralPath (Join-Path $Output 'SHA256SUMS') | ForEach-Object { $_.Substring(66) }) | Sort-Object)
            if (($entries -join "`n") -cne ($expected -join "`n")) { throw 'The archive does not contain exactly the files listed in SHA256SUMS.' }
        }
        # Replace only the explicitly named package when -Force was supplied.
        [IO.File]::Move($stage, $archive, [bool]$Force)
    } finally { if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage } }
    $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
    [IO.File]::WriteAllText($hashFile, ($hash + '  ' + [IO.Path]::GetFileName($archive) + [Environment]::NewLine), [Text.UTF8Encoding]::new($false))
    Write-Host "SHA256 $hash"
} finally { Pop-Location }
