param([string]$Output = 'artifacts/publish/win-x64', [string]$VerificationOutput = '', [switch]$ProductOnly)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'dependency-inventory.ps1')
# Resolve against the caller's PowerShell location before moving to the repository;
# [IO.Path]::GetFullPath alone would use the process start directory instead.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
$destination = [IO.Path]::GetFullPath($Output, $callerLocation)
# The verification tool is a build and test tool: it is published beside the distribution,
# never into it. -ProductOnly (used by package.ps1) skips it.
if (-not $VerificationOutput) { $VerificationOutput = [IO.Path]::TrimEndingDirectorySeparator($destination) + '-verification' }
$verification = [IO.Path]::GetFullPath($VerificationOutput, $callerLocation)
Push-Location $repo
try {
    if (Test-Path -LiteralPath $destination) { throw 'Build output must be absent; choose a fresh directory to avoid stale distribution files.' }
    if (-not $ProductOnly -and (Test-Path -LiteralPath $verification)) { throw 'Verification output must be absent; choose a fresh -VerificationOutput directory.' }
    dotnet restore src/Folira/Folira.csproj -r win-x64 --locked-mode
    if ($LASTEXITCODE) { throw 'Restore failed' }
    if (-not $ProductOnly) {
        dotnet restore src/Folira.Verification/Folira.Verification.csproj -r win-x64 --locked-mode
        if ($LASTEXITCODE) { throw 'Verification restore failed' }
    }
    $commit = (git rev-parse HEAD).Trim()
    if ($LASTEXITCODE) { throw 'Cannot establish source commit' }
    $status = @(git status --porcelain --untracked-files=all)
    $dirty = $status.Count -gt 0
    $sdk = (dotnet --version).Trim()
    $suffix = $commit; if ($dirty) { $suffix += '.dirty' }
    dotnet publish src/Folira/Folira.csproj -c Release -r win-x64 --self-contained true --no-restore -p:PublishSingleFile=false "-p:SourceRevisionId=$suffix" -o $destination
    if ($LASTEXITCODE) { throw 'Publish failed' }
    if (Get-ChildItem -LiteralPath $destination -Recurse -Filter 'folira-verify*') { throw 'The distribution output must not contain the verification tool.' }
    New-Item -ItemType Directory (Join-Path $destination 'licenses') | Out-Null
    Copy-Item LICENSE,THIRD-PARTY-NOTICES.txt,README.md,ROADMAP.md,CONTRIBUTING.md $destination
    New-Item -ItemType Directory (Join-Path $destination 'docs') | Out-Null
    New-Item -ItemType Directory (Join-Path $destination 'scripts') | Out-Null
    Copy-Item scripts/register-claude.ps1 (Join-Path $destination 'scripts')
    $publicDocs = @('docs/ACCESS.md', 'docs/CLIENT-COMPATIBILITY.md', 'docs/INSTALL.md', 'docs/TOOLS.md', 'docs/VALIDATION.md')
    Copy-Item -LiteralPath $publicDocs -Destination (Join-Path $destination 'docs')
    Copy-Item third_party/* (Join-Path $destination 'licenses')
    $assets = Get-Content src/Folira/obj/project.assets.json -Raw | ConvertFrom-Json -AsHashtable
    $deps = Get-Content (Join-Path $destination 'folira.deps.json') -Raw | ConvertFrom-Json -AsHashtable
    $runtimeConfig = Get-Content (Join-Path $destination 'folira.runtimeconfig.json') -Raw | ConvertFrom-Json -AsHashtable
    $framework = @($runtimeConfig.runtimeOptions.includedFrameworks | Where-Object name -EQ 'Microsoft.NETCore.App')
    if ($framework.Count -ne 1) { throw 'Expected one self-contained .NET runtime framework' }
    $runtimeVersion = $framework[0].version
    # The SDK resolves framework packs either from a NuGet package folder (downloaded during
    # restore) or from the packs directory of the .NET installation when that already holds the
    # requested version. Ask it which one it used instead of assuming the download layout.
    $packageFolders = @($assets.packageFolders.Keys)
    $resolution = Get-ResolvedFrameworkPacks -Project src/Folira/Folira.csproj -RuntimeIdentifier win-x64
    $appHost = @($resolution.packs | Where-Object kind -EQ 'apphost')
    $runtimePack = @($resolution.packs | Where-Object { $_.kind -eq 'runtime' -and $_.framework -eq 'Microsoft.NETCore.App' })
    $windowsSdk = @($resolution.packs | Where-Object { $_.kind -eq 'runtime' -and $_.framework -eq 'Microsoft.Windows.SDK.NET.Ref' })
    if ($appHost.Count -ne 1 -or $runtimePack.Count -ne 1 -or $windowsSdk.Count -ne 1) { throw 'Expected one resolved apphost, .NET runtime and Windows SDK pack' }
    if ($appHost[0].id -ne 'Microsoft.NETCore.App.Host.win-x64' -or $runtimePack[0].id -ne 'Microsoft.NETCore.App.Runtime.win-x64' -or $windowsSdk[0].id -ne 'Microsoft.Windows.SDK.NET.Ref') { throw 'Unexpected framework pack identity' }
    if ($appHost[0].version -ne $runtimeVersion -or $runtimePack[0].version -ne $runtimeVersion) { throw "Resolved runtime/apphost packs do not match the bundled runtime $runtimeVersion" }
    $restoredSdk = @($assets.project.frameworks.Values.downloadDependencies | Where-Object name -EQ 'Microsoft.Windows.SDK.NET.Ref')
    if ($restoredSdk.Count -and $restoredSdk[0].version.Trim('[',']').Split(',')[0].Trim() -ne $windowsSdk[0].version) { throw 'Resolved Windows SDK pack differs from the restored version' }
    $sources = @{}
    foreach ($key in $assets.libraries.Keys) { $sources[$key] = Resolve-DependencySource -Key $key -Folder (Find-PackageFolder -Key $key -PackageFolders $packageFolders) -PackageFolders $packageFolders }
    foreach ($pack in @($appHost[0], $runtimePack[0], $windowsSdk[0])) {
        $key = "$($pack.id)/$($pack.version)"
        $sources[$key] = Resolve-DependencySource -Key $key -Folder $pack.folder -PackageFolders $packageFolders -PacksRoot $resolution.packsRoot
        Write-Host "Framework pack $key from $($sources[$key].kind): $($pack.folder)$(if ($pack.kind -eq 'apphost') { " (apphost $($pack.path))" })"
    }
    $inventory = foreach ($key in $sources.Keys | Sort-Object) {
        $source = $sources[$key]
        $metadata = Get-DependencyMetadata -Key $key -Source $source
        $noticeFolder = Join-Path $destination ('licenses/' + $key.Replace('/','-'))
        New-Item -ItemType Directory $noticeFolder | Out-Null
        foreach ($file in @($metadata.metadataFiles) + @($metadata.noticeFiles)) {
            $target = Join-Path $noticeFolder $file.name
            New-Item -ItemType Directory -Force (Split-Path -Parent $target) | Out-Null
            Copy-Item -LiteralPath $file.path -Destination $target
        }
        $shipped = @($deps.libraries.Keys | Where-Object { $_ -eq $key -or $_ -eq "runtimepack.$key" }).Count -gt 0
        [pscustomobject]@{ package=$key; scope= $(if ($key -like 'Microsoft.Windows.SDK.NET.Ref/*') { 'two redistributable WinRT assemblies; SDK reference pack otherwise build-only' } elseif ($shipped) { 'runtime dependency' } elseif ($key -like 'Microsoft.NETCore.App.Host.*') { 'apphost template compiled into folira.exe' } else { 'restored dependency; may be reference/build-only' }); source=$source.kind; metadataSource=$metadata.metadataSource; license=$metadata.license; licenseUrl=$metadata.licenseUrl; copyright=$metadata.copyright; noticeFiles=@($metadata.noticeFiles | ForEach-Object name) }
    }
    foreach ($entry in @($inventory | Where-Object source -NE 'nuget-package-folder')) { Write-Host "Inventory $($entry.package) [$($entry.source)]: licence '$($entry.license)'; notices $($entry.noticeFiles -join ', ')" }
    $inventory | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $destination 'dependencies.json') -Encoding utf8NoBOM
    # Hash every tracked and untracked source file reported by Git, including dirty content.
    # This binds a dirty candidate to reviewable bytes; it is not a signed attestation.
    $sourceFiles = @(git ls-files --cached --others --exclude-standard | Sort-Object -Unique)
    $sourceInventory = foreach ($file in $sourceFiles) { if (Test-Path -LiteralPath $file -PathType Leaf) { [pscustomobject]@{ path=$file.Replace('\','/'); sha256=(Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLowerInvariant() } } }
    $sourceInventory | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $destination 'source-files.json') -Encoding utf8NoBOM
    [xml]$project = Get-Content src/Folira/Folira.csproj
    $version = [string]$project.Project.PropertyGroup.Version
    $signature = Get-AuthenticodeSignature -LiteralPath (Join-Path $destination 'folira.exe')
    $manifest = [ordered]@{ schemaVersion=1; product='Folira MCP'; version=$version; runtimeIdentifier='win-x64'; selfContained=$true; runtimeVersion=$runtimeVersion; sdkVersion=$sdk; sourceCommit=$commit; sourceDirty=$dirty; sourceInventory='source-files.json'; sourceInventorySha256=(Get-FileHash (Join-Path $destination 'source-files.json')).Hash.ToLowerInvariant(); builtUtc=[DateTime]::UtcNow.ToString('o'); signing=[string]$signature.Status; provenance='unsigned local build; source hash inventory, no CI attestation, no bit-for-bit ZIP reproducibility claim'; mandatoryReleaseGates='See docs/VALIDATION.md for recorded checks and pending release validation.' }
    $manifest | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $destination 'build-manifest.json') -Encoding utf8NoBOM
    $files = Get-ChildItem -LiteralPath $destination -File -Recurse | Sort-Object FullName
    $files | ForEach-Object { (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash.ToLowerInvariant() + '  ' + [IO.Path]::GetRelativePath($destination,$_.FullName).Replace('\','/') } | Set-Content (Join-Path $destination 'SHA256SUMS') -Encoding utf8NoBOM
    Write-Host "Unsigned local candidate: $destination (runtime $runtimeVersion; source dirty=$dirty)"
    if (-not $ProductOnly) {
        # Self-contained with the same pinned runtime, so CI and clean hosts can run it without an SDK.
        dotnet publish src/Folira.Verification/Folira.Verification.csproj -c Release -r win-x64 --self-contained true --no-restore -p:PublishSingleFile=false "-p:SourceRevisionId=$suffix" -o $verification
        if ($LASTEXITCODE) { throw 'Verification publish failed' }
        Write-Host "Verification tool (not for distribution): $verification\folira-verify.exe"
    }
} finally { Pop-Location }
