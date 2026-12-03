# Dot-sourced by build.ps1. Locates restored packages and framework packs and reads their
# licence metadata. A framework pack (runtime, apphost, Windows SDK reference) is either
# downloaded into a NuGet package folder or taken from the packs directory of the .NET
# installation when that installation already holds the requested version (hosted CI images
# do). Both layouts are recorded truthfully; anything else fails the build.

function Get-ResolvedFrameworkPacks {
    param([Parameter(Mandatory)][string]$Project, [Parameter(Mandatory)][string]$RuntimeIdentifier)
    # Ask the SDK which pack folders it resolved, with the same properties build.ps1 publishes with.
    $json = dotnet msbuild $Project -nologo -t:ResolveFrameworkReferences -p:Configuration=Release "-p:RuntimeIdentifier=$RuntimeIdentifier" -p:SelfContained=true -p:PublishSingleFile=false -getItem:ResolvedAppHostPack -getItem:ResolvedRuntimePack -getProperty:NetCoreTargetingPackRoot
    if ($LASTEXITCODE) { throw 'Cannot resolve framework packs' }
    $result = ($json -join "`n") | ConvertFrom-Json -AsHashtable
    $packs = foreach ($item in @($result.Items.ResolvedAppHostPack) + @($result.Items.ResolvedRuntimePack)) {
        if (-not $item.PackageDirectory) { throw "Incomplete framework pack resolution: $($item.Identity) has no PackageDirectory" }
        $id = [string]$item.NuGetPackageId; $version = [string]$item.NuGetPackageVersion
        if (-not $id -and -not $version) {
            # A pack taken from <packsRoot>/<id>/<version> carries no NuGet metadata; the folder names
            # are its identity. Resolve-DependencySource confirms the folder really is that location.
            $directory = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath([string]$item.PackageDirectory))
            $version = Split-Path -Leaf $directory; $id = Split-Path -Leaf (Split-Path -Parent $directory)
        }
        elseif (-not $id -or -not $version) { throw "Incomplete framework pack resolution: $($item.Identity) ($($item | ConvertTo-Json -Compress))" }
        [pscustomobject]@{ kind=$(if ($item.Identity -eq 'AppHost') { 'apphost' } else { 'runtime' }); framework=[string]$item.FrameworkName; id=$id; version=$version; folder=[string]$item.PackageDirectory; path=[string]$item.Path }
    }
    [pscustomobject]@{ packsRoot=[string]$result.Properties.NetCoreTargetingPackRoot; packs=@($packs) }
}

function Test-PathUnder([string]$Path, [string]$Root) {
    if (-not $Root) { return $false }
    $full = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($Path))
    $base = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($Root))
    return $full.StartsWith($base + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)
}

# Classifies an existing package folder. Throws when it is neither a NuGet package folder entry
# nor exactly <packsRoot>/<id>/<version> of the .NET installation.
function Resolve-DependencySource {
    param([Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][string]$Folder, [string[]]$PackageFolders = @(), [string]$PacksRoot = '')
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { throw "Missing resolved package: $Key ($Folder)" }
    $id, $version = $Key.Split('/', 2)
    foreach ($cache in $PackageFolders) {
        if (Test-PathUnder $Folder $cache) { return [pscustomobject]@{ kind='nuget-package-folder'; folder=$Folder; root=$cache } }
    }
    if ($PacksRoot) {
        $expected = [IO.Path]::GetFullPath((Join-Path (Join-Path $PacksRoot $id) $version))
        if ([string]::Equals([IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($Folder)), $expected, [StringComparison]::OrdinalIgnoreCase)) {
            return [pscustomobject]@{ kind='dotnet-installation-packs'; folder=$Folder; root=(Split-Path -Parent ([IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($PacksRoot)))) }
        }
    }
    throw "Resolved package is outside the NuGet package folders and the .NET packs directory: $Key ($Folder)"
}

function Find-PackageFolder {
    param([Parameter(Mandatory)][string]$Key, [string[]]$PackageFolders = @())
    foreach ($cache in $PackageFolders) {
        $candidate = Join-Path $cache $Key.ToLowerInvariant()
        if (Test-Path -LiteralPath $candidate) { return $candidate }
    }
    throw "Missing resolved package: $Key"
}

# Returns licence metadata and the files to bundle (absolute path plus bundled relative name).
function Get-DependencyMetadata {
    param([Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)]$Source)
    $folder = $Source.folder
    $notices = @(Get-ChildItem -LiteralPath $folder -Recurse -File | Where-Object { $_.Name -match '(^|[._-])(LICENSE|LICENCE|NOTICE|THIRD.PARTY)' -and $_.Extension -ne '.dll' } |
        ForEach-Object { [pscustomobject]@{ path=$_.FullName; name=[IO.Path]::GetRelativePath($folder, $_.FullName).Replace('\','/') } })
    if ($Source.kind -eq 'nuget-package-folder') {
        $nuspec = Get-ChildItem -LiteralPath $folder -Filter '*.nuspec' | Select-Object -First 1
        if (-not $nuspec) { throw "Missing package metadata: $Key" }
        [xml]$metadata = Get-Content -LiteralPath $nuspec.FullName
        $license = [string]$metadata.package.metadata.license.InnerText
        if (-not $license) { if ($metadata.package.metadata.licenseUrl) { $license = 'Custom terms; see licenseUrl and bundled notices' } else { throw "Missing license metadata: $Key" } }
        return [pscustomobject]@{ license=$license; licenseUrl=[string]$metadata.package.metadata.licenseUrl; copyright=[string]$metadata.package.metadata.copyright
            metadataSource='package nuspec'; metadataFiles=@([pscustomobject]@{ path=$nuspec.FullName; name=$nuspec.Name }); noticeFiles=$notices }
    }
    if ($Source.kind -ne 'dotnet-installation-packs') { throw "Unknown dependency source for ${Key}: $($Source.kind)" }
    # Installed packs carry no nuspec and usually no notices of their own; the licence and
    # third-party notices of the .NET installation that supplied the pack apply to it.
    $installationLicense = Get-ChildItem -LiteralPath $Source.root -File | Where-Object Name -EQ 'LICENSE.txt' | Select-Object -First 1
    if (-not $installationLicense) { throw "Missing .NET installation licence for installed pack: $Key ($($Source.root))" }
    $installationFiles = @($installationLicense) + @(Get-ChildItem -LiteralPath $Source.root -File | Where-Object Name -EQ 'ThirdPartyNotices.txt')
    $text = @(Get-Content -LiteralPath $installationLicense.FullName | Where-Object { $_.Trim() })
    if (-not $text) { throw "Empty .NET installation licence for installed pack: $Key" }
    $title = $text[0].Trim()
    $license = if ($title -match '^The MIT License') { 'MIT' } else { "Custom terms; see bundled dotnet-installation/LICENSE.txt ($title)" }
    $copyright = [string](@($text | Where-Object { $_ -match '^\s*Copyright' } | Select-Object -First 1) -join '').Trim()
    return [pscustomobject]@{ license=$license; licenseUrl=''; copyright=$copyright
        metadataSource='.NET installation licence files (installed packs carry no nuspec)'
        metadataFiles=@()
        noticeFiles=@($notices) + @($installationFiles | ForEach-Object { [pscustomobject]@{ path=$_.FullName; name='dotnet-installation/' + $_.Name } }) }
}
