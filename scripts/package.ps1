param([string]$Output = '', [string]$Zip = '', [switch]$Force, [switch]$AllowDirty)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
# Relative -Zip/-Output values (and their defaults) resolve against the caller's
# PowerShell location, captured before moving to the repository.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
Push-Location $repo
try {
    $sourceStatus = @(git status --porcelain --untracked-files=all)
    if ($LASTEXITCODE) { throw 'Cannot establish source status' }
    if ($sourceStatus.Count -gt 0 -and -not $AllowDirty) { throw 'Distribution requires a clean committed tree. Commit reviewed changes first, or use explicit -AllowDirty for an experimental local package.' }
    [xml]$project = Get-Content src/Folira/Folira.csproj
    $version = [string]$project.Project.PropertyGroup.Version
    if (-not $Zip) { $Zip = "artifacts/folira-$version-win-x64.zip" }
    $archive = [IO.Path]::GetFullPath($Zip, $callerLocation)
    $hashFile = $archive + '.sha256'
    if (((Test-Path -LiteralPath $archive) -or (Test-Path -LiteralPath $hashFile)) -and -not $Force) { throw 'Package or checksum already exists; use a new destination or explicit -Force.' }
    if (-not $Output) { $Output = 'artifacts/publish/package-' + [guid]::NewGuid().ToString('N') }
    $Output = [IO.Path]::GetFullPath($Output, $callerLocation)
    # The distribution contains the product only; the verification tool is never packaged.
    & (Join-Path $PSScriptRoot 'build.ps1') -Output $Output -ProductOnly
    $stage = Join-Path (Split-Path -Parent $archive) ([IO.Path]::GetFileNameWithoutExtension($archive) + '.' + [guid]::NewGuid().ToString('N') + '.zip')
    New-Item -ItemType Directory -Force (Split-Path -Parent $archive) | Out-Null
    try {
        Compress-Archive -Path (Join-Path $Output '*') -DestinationPath $stage
        # Replace only the explicitly named package when -Force was supplied.
        [IO.File]::Move($stage, $archive, [bool]$Force)
    } finally { if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage } }
    $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
    [IO.File]::WriteAllText($hashFile, ($hash + '  ' + [IO.Path]::GetFileName($archive) + [Environment]::NewLine), [Text.UTF8Encoding]::new($false))
    Write-Host "SHA256 $hash"
} finally { Pop-Location }
