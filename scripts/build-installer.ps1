param(
    [Parameter(Mandatory)][string]$FromBuild,
    [string]$Output = 'artifacts/installer',
    [string]$Staging = '',
    [string]$Iscc = '',
    [string]$Preprocessed = '',
    [switch]$AllowDirty,
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
# Assert-BuildOutput: the checks package.ps1 -FromBuild applies to an existing build.ps1 output.
. (Join-Path $PSScriptRoot 'build-output.ps1')
# Relative paths resolve against the caller's PowerShell location, captured before moving to the repository.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
function Resolve-CallerPath([string]$Path) { [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($Path, $callerLocation)) }
function Get-Sha256([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
# Ordinal order, so two listings of the same files always compare equal.
function Sort-Ordinal([string[]]$Values) { $copy = [string[]]@($Values); [Array]::Sort($copy, [StringComparer]::Ordinal); $copy }
function Get-RelativeFiles([string]$Directory) {
    Sort-Ordinal @(Get-ChildItem -LiteralPath $Directory -Recurse -File -Force | ForEach-Object { [IO.Path]::GetRelativePath($Directory, $_.FullName).Replace('\','/') })
}

# Builds Folira-Setup-<version>-win-x64.exe from an existing, verified build.ps1 product output.
# The build output is only read: the payload (product files plus desktop\ with Folira Setup) is
# assembled in a fresh staging folder, Folira Setup's self-test runs against that layout, and
# installer-payload.json records every staged file with its origin and SHA256.
$FromBuild = Resolve-CallerPath $FromBuild
$Output = Resolve-CallerPath $Output
# Kept short: ISCC reads payload files through paths below 260 characters only.
if (-not $Staging) { $Staging = Join-Path $repo ('artifacts/installer-stage-' + [guid]::NewGuid().ToString('N').Substring(0, 8)) }
$Staging = Resolve-CallerPath $Staging
if ($Preprocessed) { $Preprocessed = Resolve-CallerPath $Preprocessed }

# Inno Setup 6: -Iscc, else a per-user or machine-wide installation.
if ($Iscc) {
    $Iscc = Resolve-CallerPath $Iscc
    if (-not (Test-Path -LiteralPath $Iscc -PathType Leaf)) { throw "ISCC.exe not found at $Iscc." }
} else {
    $candidates = @((Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'))
    if (${env:ProgramFiles(x86)}) { $candidates += Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6\ISCC.exe' }
    if ($env:ProgramFiles) { $candidates += Join-Path $env:ProgramFiles 'Inno Setup 6\ISCC.exe' }
    $Iscc = @($candidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1)[0]
    if (-not $Iscc) { throw "ISCC.exe (Inno Setup 6) was not found in: $($candidates -join '; '). Install Inno Setup 6 or pass -Iscc." }
}

Push-Location $repo
try {
    $sourceStatus = @(git status --porcelain --untracked-files=all)
    if ($LASTEXITCODE) { throw 'Cannot establish source status' }
    $dirty = $sourceStatus.Count -gt 0
    if ($dirty -and -not $AllowDirty) { throw 'The installer requires a clean committed tree. Commit reviewed changes first, or use explicit -AllowDirty for an experimental local installer.' }
    $head = (git rev-parse HEAD).Trim()
    if ($LASTEXITCODE) { throw 'Cannot establish source commit' }
    $manifest = Assert-BuildOutput $FromBuild $head ([bool]$AllowDirty)
    [xml]$project = Get-Content src/Folira/Folira.csproj
    $projectVersion = [string]$project.Project.PropertyGroup.Version
    if (-not $AllowDirty -and $manifest.version -ne $projectVersion) { throw "build-manifest.json version $($manifest.version) differs from Folira.csproj $projectVersion." }
    $version = [string]$manifest.version
    # The version names the setup file and the version folder of the installation.
    if ($version -notmatch '^[0-9A-Za-z][0-9A-Za-z.+-]*$') { throw "Version '$version' cannot name the installer and its version folder." }

    $baseName = "Folira-Setup-$version-win-x64"
    $setup = Join-Path $Output "$baseName.exe"
    $hashFile = $setup + '.sha256'
    $payloadCopy = Join-Path $Output "$baseName.payload.json"
    if (((Test-Path -LiteralPath $setup) -or (Test-Path -LiteralPath $hashFile) -or (Test-Path -LiteralPath $payloadCopy)) -and -not $Force) { throw 'Installer, checksum or payload manifest already exists; use a new -Output or explicit -Force.' }
    if ($Preprocessed -and (Test-Path -LiteralPath $Preprocessed)) { throw '-Preprocessed must name a file that does not exist yet.' }
    if (Test-Path -LiteralPath $Staging) { throw 'Staging folder must be absent; choose a fresh -Staging directory.' }
    New-Item -ItemType Directory $Staging | Out-Null

    # Folira Setup, self-contained on the same pinned runtime as the product.
    $desktopOut = Join-Path $Staging 'desktop-publish'
    $suffix = $head; if ($dirty) { $suffix += '.dirty' }
    dotnet publish src/Folira.Desktop/Folira.Desktop.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=false "-p:SourceRevisionId=$suffix" -o $desktopOut
    if ($LASTEXITCODE) { throw 'Folira Setup publish failed' }
    $desktopConfig = Get-Content -LiteralPath (Join-Path $desktopOut 'Folira.Desktop.runtimeconfig.json') -Raw | ConvertFrom-Json
    $frameworks = @($desktopConfig.runtimeOptions.includedFrameworks)
    $netcore = @($frameworks | Where-Object name -EQ 'Microsoft.NETCore.App')
    $windowsDesktop = @($frameworks | Where-Object name -EQ 'Microsoft.WindowsDesktop.App')
    if ($netcore.Count -ne 1 -or $windowsDesktop.Count -ne 1) { throw 'Folira Setup is not a self-contained Windows desktop publish.' }
    if ($netcore[0].version -ne $manifest.runtimeVersion) { throw "Folira Setup bundles .NET $($netcore[0].version), the product $($manifest.runtimeVersion)." }
    $desktopItems = @(Get-ChildItem -LiteralPath $desktopOut -Recurse -Force)
    if (@($desktopItems | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }).Count) { throw 'Folira Setup output contains a reparse point.' }
    if (@($desktopItems | Where-Object Name -Like 'folira-verify*').Count) { throw 'Folira Setup output must not contain the verification tool.' }

    # The payload: a copy of the checked build output plus desktop\.
    $payload = Join-Path $Staging 'payload'
    if (Test-Path -LiteralPath (Join-Path $FromBuild 'desktop')) { throw 'The build output already has a desktop folder.' }
    if (Test-Path -LiteralPath (Join-Path $FromBuild 'installer-payload.json')) { throw 'The build output already has an installer-payload.json.' }
    Copy-Item -LiteralPath $FromBuild -Destination $payload -Recurse
    Copy-Item -LiteralPath $desktopOut -Destination (Join-Path $payload 'desktop') -Recurse
    $productFiles = @(@('SHA256SUMS') + @(Get-Content -LiteralPath (Join-Path $FromBuild 'SHA256SUMS') | ForEach-Object { $_.Substring(66) }))
    foreach ($entry in Get-Content -LiteralPath (Join-Path $FromBuild 'SHA256SUMS')) {
        if ((Get-Sha256 (Join-Path $payload $entry.Substring(66))) -ne $entry.Substring(0, 64)) { throw "Staged copy differs from the build: $($entry.Substring(66))" }
    }
    $desktopFiles = @(Get-RelativeFiles $desktopOut | ForEach-Object { 'desktop/' + $_ })
    $staged = @(Get-RelativeFiles $payload)
    if (($staged -join "`n") -cne ((Sort-Ordinal @($productFiles + $desktopFiles)) -join "`n")) { throw 'The staged payload does not hold exactly the build files and Folira Setup.' }
    if (@($staged | Where-Object { ($_ -split '/')[-1] -like 'folira-verify*' }).Count) { throw 'The staged payload must not contain the verification tool.' }
    $longest = ($staged | ForEach-Object { (Join-Path $payload $_).Length } | Measure-Object -Maximum).Maximum
    if ($longest -ge 260) { throw "A staged file path has $longest characters; ISCC needs paths below 260. Pass a shorter -Staging folder." }

    $files = foreach ($relative in $staged) {
        [pscustomobject]@{ path=$relative; sha256=(Get-Sha256 (Join-Path $payload $relative)); origin=$(if ($relative.StartsWith('desktop/')) { 'desktop-publish' } else { 'product-build' }) }
    }
    $payloadManifest = [ordered]@{
        schemaVersion = 1
        product = 'Folira MCP installer payload'
        version = $version
        installFolder = "app-$version"
        productBuild = [ordered]@{ sourceCommit=$manifest.sourceCommit; sourceDirty=$manifest.sourceDirty; runtimeVersion=$manifest.runtimeVersion; sdkVersion=$manifest.sdkVersion; builtUtc=$manifest.builtUtc; sha256sums=(Get-Sha256 (Join-Path $payload 'SHA256SUMS')); note='product-build files are copied unchanged from the checked build.ps1 output; SHA256SUMS lists them' }
        desktopPublish = [ordered]@{ project='src/Folira.Desktop/Folira.Desktop.csproj'; sourceCommit=$head; sourceDirty=$dirty; runtimeVersion=$netcore[0].version; windowsDesktopRuntimeVersion=$windowsDesktop[0].version; sdkVersion=(dotnet --version).Trim(); folder='desktop' }
        createdUtc = [DateTime]::UtcNow.ToString('o')
        signing = 'unsigned'
        files = @($files)
    }
    $payloadJson = Join-Path $payload 'installer-payload.json'
    $payloadManifest | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $payloadJson -Encoding utf8NoBOM

    # Folira Setup's self-test against the staged layout: desktop\Folira.Desktop.exe finds
    # ..\folira.exe and drives it with client locations and the registration record inside a
    # fresh temporary folder.
    $selfTestDir = Join-Path ([IO.Path]::GetTempPath()) ('folira-installer-self-test-' + [guid]::NewGuid().ToString('N'))
    # A GUI executable: piping its output makes PowerShell redirect it and wait for the exit.
    $selfTest = @(& (Join-Path $payload 'desktop\Folira.Desktop.exe') --self-test $selfTestDir | ForEach-Object { "$_" })
    $selfTestExit = $LASTEXITCODE
    $selfTest | ForEach-Object { Write-Host "  $_" }
    if ($selfTestExit) { throw "Folira Setup self-test failed on the staged layout (evidence: $selfTestDir)." }
    $engineLine = 'engine ' + (Join-Path $payload 'folira.exe')
    if (-not ($selfTest -contains $engineLine)) { throw 'Folira Setup self-test did not drive the staged folira.exe.' }
    Remove-Item -LiteralPath $selfTestDir -Recurse -Force

    # The self-test must not have changed the payload.
    $after = @(Get-RelativeFiles $payload | Where-Object { $_ -ne 'installer-payload.json' })
    if (($after -join "`n") -cne ($staged -join "`n")) { throw 'The staged payload changed during the self-test.' }
    foreach ($file in $files) { if ((Get-Sha256 (Join-Path $payload $file.path)) -ne $file.sha256) { throw "Staged file changed during the self-test: $($file.path)" } }

    $compiled = Join-Path $Staging 'setup'
    $icon = Join-Path $repo 'src/Folira.Desktop/Assets/folira.ico'
    $isccArgs = @("/O$compiled", "/F$baseName", "/DBuildVersion=$version", "/DBuildPayload=$payload", "/DBuildIcon=$icon")
    if ($Preprocessed) { $isccArgs += "/DSavePreprocessed=$Preprocessed" }
    $compileLog = @(& $Iscc @isccArgs (Join-Path $repo 'installer/Folira.iss') 2>&1 | ForEach-Object { "$_" })
    $compileExit = $LASTEXITCODE
    $compileLog | Set-Content -LiteralPath (Join-Path $Staging 'iscc.log') -Encoding utf8NoBOM
    $warnings = @($compileLog | Where-Object { $_ -match '^\s*Warning' })
    $compileLog | Where-Object { $_ -match 'Warning|Error|Successful|Compile aborted' } | ForEach-Object { Write-Host "  ISCC: $_" }
    if ($compileExit) { throw "ISCC failed with exit code $compileExit; see $(Join-Path $Staging 'iscc.log')." }
    $built = Join-Path $compiled "$baseName.exe"
    if (-not (Test-Path -LiteralPath $built -PathType Leaf)) { throw 'ISCC reported success but produced no setup file.' }

    New-Item -ItemType Directory -Force $Output | Out-Null
    [IO.File]::Move($built, $setup, [bool]$Force)
    Copy-Item -LiteralPath $payloadJson -Destination $payloadCopy -Force:$Force
    $hash = Get-Sha256 $setup
    [IO.File]::WriteAllText($hashFile, ($hash + '  ' + [IO.Path]::GetFileName($setup) + [Environment]::NewLine), [Text.UTF8Encoding]::new($false))
    Write-Host "Unsigned local installer: $setup"
    Write-Host "SHA256 $hash"
    Write-Host "Payload manifest: $payloadCopy ($($files.Count) files); staging kept for review: $Staging"
    Write-Host "ISCC warnings: $($warnings.Count)"
    if ($Preprocessed) { Write-Host "Preprocessed script: $Preprocessed" }
} finally { Pop-Location }
