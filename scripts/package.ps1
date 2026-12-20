param([string]$Output = '', [string]$Zip = '', [string]$FromBuild = '', [switch]$Force, [switch]$AllowDirty)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
# Relative -Zip/-Output/-FromBuild values (and their defaults) resolve against the caller's
# PowerShell location, captured before moving to the repository.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
# Assert-BuildOutput: the checks of an existing build.ps1 product output, shared with build-installer.ps1.
. (Join-Path $PSScriptRoot 'build-output.ps1')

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
