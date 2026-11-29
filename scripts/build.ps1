param([string]$Output = 'artifacts/publish/win-x64')
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Push-Location $repo
try {
    dotnet restore src/Folira/Folira.csproj -r win-x64 --locked-mode
    if ($LASTEXITCODE) { throw 'Restore failed' }
    dotnet publish src/Folira/Folira.csproj -c Release -r win-x64 --self-contained true --no-restore -p:PublishSingleFile=false -o $Output
    if ($LASTEXITCODE) { throw 'Publish failed' }
    $destination = [IO.Path]::GetFullPath($Output)
    New-Item -ItemType Directory -Force (Join-Path $destination 'licenses') | Out-Null
    Copy-Item LICENSE,THIRD-PARTY-NOTICES.txt,README.md,ROADMAP.md $destination
    New-Item -ItemType Directory -Force (Join-Path $destination "docs") | Out-Null
    Copy-Item docs/* (Join-Path $destination "docs")
    Copy-Item third_party/* (Join-Path $destination 'licenses')
    $assets = Get-Content src/Folira/obj/project.assets.json -Raw | ConvertFrom-Json -AsHashtable
    $keys = @($assets.libraries.Keys) + @('Microsoft.NETCore.App.Runtime.win-x64/10.0.13','Microsoft.Windows.SDK.NET.Ref/10.0.19041.57')
    $inventory = foreach ($key in $keys | Sort-Object -Unique) {
        $folder = Join-Path $env:USERPROFILE ('.nuget/packages/' + $key.ToLower())
        $nuspec = Get-ChildItem -LiteralPath $folder -Filter '*.nuspec' | Select-Object -First 1
        if (-not $nuspec) { throw "Missing package metadata: $key" }
        [xml]$metadata = Get-Content $nuspec.FullName
        $noticeFolder = Join-Path $destination ('licenses/' + $key.Replace('/','-'))
        New-Item -ItemType Directory -Force $noticeFolder | Out-Null
        Copy-Item $nuspec.FullName $noticeFolder
        Get-ChildItem -LiteralPath $folder -File | Where-Object Name -Match 'LICENSE|NOTICE' | Copy-Item -Destination $noticeFolder
        [pscustomobject]@{ package=$key; license=$metadata.package.metadata.license.'#text'; licenseUrl=$metadata.package.metadata.licenseUrl; copyright=$metadata.package.metadata.copyright }
    }
    $inventory | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $destination 'dependencies.json')
    Write-Host "Experimental unsigned self-contained output: $destination"
} finally { Pop-Location }
