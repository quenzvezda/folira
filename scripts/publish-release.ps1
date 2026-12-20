param(
    [Parameter(Mandatory)][string]$PackageDirectory,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Commit,
    [Parameter(Mandatory)][string]$Repository,
    # Runs gh with the given arguments and returns @{ ExitCode; Output }. Tests pass a fake; the
    # default calls the gh CLI, which authenticates with GH_TOKEN.
    [scriptblock]$Gh = $null
)
# Publishes a CI-verified portable ZIP and Windows installer, each with its .sha256, as a GitHub
# release for tag v<Version>. An existing release or a tag on another commit is never modified. The release is created as a
# draft, completed, checked and only then published; a draft this run created is deleted when a
# later step fails. Nothing in the package is executed.
$ErrorActionPreference = 'Stop'
if (-not $Gh) {
    [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
    $Gh = { param([string[]]$Arguments) $lines = & gh @Arguments; [pscustomobject]@{ ExitCode = $LASTEXITCODE; Output = ($lines -join "`n") } }
}
if ($Version -notmatch '^\d+\.\d+\.\d+(-[0-9A-Za-z]+(\.[0-9A-Za-z]+)*)?$') { throw "Invalid version: $Version" }
if ($Commit -notmatch '^[0-9a-f]{40}$') { throw "Expected a full lowercase commit SHA: $Commit" }
if ($Repository -notmatch '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$') { throw "Invalid repository: $Repository" }
$tag = "v$Version"
$prerelease = $Version.Contains('-')
$api = "repos/$Repository"

function Invoke-Api([string]$Method, [string]$Path, [string]$InputFile = '', [string]$ContentType = '') {
    $arguments = @('api', '--method', $Method, '-H', 'Accept: application/vnd.github+json', '-H', 'X-GitHub-Api-Version: 2022-11-28')
    if ($ContentType) { $arguments += @('-H', "Content-Type: $ContentType") }
    if ($InputFile) { $arguments += @('--input', $InputFile) }
    $arguments += $Path
    $result = & $Gh $arguments
    if ($result.ExitCode) { throw "gh api --method $Method $Path failed with exit code $($result.ExitCode)." }
    if ([string]::IsNullOrWhiteSpace($result.Output)) { return }
    $result.Output | ConvertFrom-Json
}

function Test-SameNames([string[]]$Actual, [string[]]$Expected) { (@($Actual | Sort-Object) -join "`n") -ceq (@($Expected | Sort-Object) -join "`n") }

function Write-Body($Value) {
    $path = Join-Path $work ([guid]::NewGuid().ToString('N') + '.json')
    [IO.File]::WriteAllText($path, ($Value | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))
    $path
}

# Commit the tag resolves to, following annotated tags, or $null when the tag does not exist.
function Get-TagCommit {
    $ref = @(Invoke-Api GET "$api/git/matching-refs/tags/$tag" | Where-Object ref -CEQ "refs/tags/$tag")
    if (-not $ref.Count) { return $null }
    $object = $ref[0].object
    for ($depth = 0; $object.type -eq 'tag' -and $depth -lt 5; $depth++) { $object = (Invoke-Api GET "$api/git/tags/$($object.sha)").object }
    if ($object.type -ne 'commit') { throw "Tag $tag does not resolve to a commit." }
    $object.sha
}

# Every release (published or draft) whose tag is $tag. Listing includes drafts for a token
# with push access; the endpoint for a single tag returns published releases only.
function Get-TagReleases {
    $found = @()
    for ($page = 1; $page -le 50; $page++) {
        $batch = @(Invoke-Api GET "$api/releases?per_page=100&page=$page")
        $found += @($batch | Where-Object tag_name -CEQ $tag)
        if ($batch.Count -lt 100) { return $found }
    }
    throw 'Too many releases to list.'
}

function Remove-OwnDraft([long]$Id) {
    try {
        $current = Invoke-Api GET "$api/releases/$Id"
        if ($current.draft -ne $true) { Write-Warning "Release $Id is no longer a draft; it was left unchanged and needs manual review."; return }
        Invoke-Api DELETE "$api/releases/$Id" | Out-Null
        Write-Host "Deleted draft release $Id created by this run."
    } catch { Write-Warning "Could not delete draft release ${Id}: $($_.Exception.Message). Delete it manually." }
}

# --- Local checks: nothing is written to GitHub until the package is consistent. ---
$directory = [IO.Path]::GetFullPath($PackageDirectory, (Get-Location -PSProvider FileSystem).ProviderPath)
$zipName = "folira-$Version-win-x64.zip"
$setupName = "Folira-Setup-$Version-win-x64.exe"
# The release downloads; each is published with its .sha256 beside it.
$downloads = @(@{ name = $zipName; type = 'application/zip' }, @{ name = $setupName; type = 'application/octet-stream' })
$expectedFiles = @($downloads | ForEach-Object { $_.name; "$($_.name).sha256" }) + 'release-notes.md'
$present = @(Get-ChildItem -LiteralPath $directory -Recurse -Force | ForEach-Object { [IO.Path]::GetRelativePath($directory, $_.FullName).Replace('\','/') })
if (-not (Test-SameNames $present $expectedFiles)) { throw "Package directory must contain exactly: $($expectedFiles -join ', '). Found: $($present -join ', ')" }
$assets = foreach ($download in $downloads) {
    $path = Join-Path $directory $download.name
    $line = (Get-Content -LiteralPath "$path.sha256" -Raw).Trim()
    if ($line -notmatch '^([a-f0-9]{64})  (.+)$') { throw "Expected a SHA256 checksum with filename in $($download.name).sha256." }
    if ($Matches[2] -cne $download.name) { throw "Checksum filename '$($Matches[2])' does not match $($download.name)." }
    $hash = $Matches[1]
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) { throw "SHA256 mismatch: $($download.name) does not match its .sha256." }
    @{ path = $path; type = $download.type; sha256 = $hash }
    @{ path = "$path.sha256"; type = 'text/plain'; sha256 = (Get-FileHash -LiteralPath "$path.sha256" -Algorithm SHA256).Hash.ToLowerInvariant() }
}
$assetNames = @($assets | ForEach-Object { [IO.Path]::GetFileName($_.path) })
$zipPath = Join-Path $directory $zipName
$setupPath = Join-Path $directory $setupName
$notesPath = Join-Path $directory 'release-notes.md'
# The setup file is only checked to be a Windows executable: it is never run here.
$stream = [IO.File]::OpenRead($setupPath)
try { $magic = [byte[]]::new(2); $read = $stream.Read($magic, 0, 2) } finally { $stream.Dispose() }
if ($read -ne 2 -or $magic[0] -ne 0x4D -or $magic[1] -ne 0x5A) { throw "$setupName is not a Windows executable." }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive = [IO.Compression.ZipFile]::OpenRead($zipPath)
try {
    if (@($archive.Entries | Where-Object Name -Like 'folira-verify*').Count) { throw 'The package must not contain the verification tool.' }
    $entry = $archive.GetEntry('build-manifest.json')
    if (-not $entry) { throw 'The package has no build-manifest.json.' }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { $build = $reader.ReadToEnd() | ConvertFrom-Json } finally { $reader.Dispose() }
} finally { $archive.Dispose() }
if ($build.version -cne $Version) { throw "Package version $($build.version) differs from $Version." }
if ($build.sourceCommit -cne $Commit -or $build.sourceDirty -ne $false) { throw "Package was not built from a clean checkout of $Commit." }
$notes = Get-Content -LiteralPath $notesPath -Raw
if ([string]::IsNullOrWhiteSpace($notes)) { throw 'Release notes are empty.' }
foreach ($asset in $assets) { Write-Host "Checked $([IO.Path]::GetFileName($asset.path)) ($((Get-Item -LiteralPath $asset.path).Length) bytes, sha256 $($asset.sha256))." }
Write-Host "Every download matches its checksum; $zipName was built from $Commit."

$work = Join-Path ([IO.Path]::GetTempPath()) ('folira-release-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $work | Out-Null
try {
    # --- Existing state: an existing release or a tag elsewhere is left untouched. ---
    $tagCommit = Get-TagCommit
    $existing = @(Get-TagReleases)
    $published = @($existing | Where-Object draft -NE $true)
    if ($published.Count) {
        if ($tagCommit -eq $Commit) { Write-Host "Release $tag already exists for $Commit ($($published[0].html_url)); already released, nothing to do."; return }
        if ($tagCommit) {
            Write-Host "::notice title=Release not created::$tag was already released from commit $tagCommit. Bump <Version> in src/Folira/Folira.csproj to release $Commit."
            return
        }
        throw "Release $tag exists but its tag is missing; review it manually."
    }
    if ($existing.Count) { throw "A draft release for $tag already exists (id $($existing[0].id)); review or delete it manually before releasing." }
    if ($tagCommit -and $tagCommit -ne $Commit) { throw "Tag $tag already points to $tagCommit, not $Commit; it was not changed." }
    if ($tagCommit) { Write-Host "Tag $tag already points to $Commit without a release; creating the release for it." }

    # --- Draft, assets, checks, publish. ---
    $makeLatest = if ($prerelease) { 'false' } else { 'true' }
    $draft = Invoke-Api POST "$api/releases" (Write-Body ([ordered]@{ tag_name = $tag; target_commitish = $Commit; name = "Folira $Version"; body = $notes; draft = $true; prerelease = $prerelease; make_latest = $makeLatest; generate_release_notes = $false }))
    if (-not $draft.id -or $draft.draft -ne $true) { throw 'GitHub did not return a draft release.' }
    $releaseId = [long]$draft.id
    Write-Host "Created draft release $releaseId for $tag."
    $isPublished = $false
    try {
        $uploadBase = ([string]$draft.upload_url) -replace '\{.*$', ''
        if ($uploadBase -notmatch '^https://') { throw 'GitHub returned no upload URL.' }
        foreach ($asset in $assets) {
            $name = [IO.Path]::GetFileName($asset.path)
            $size = (Get-Item -LiteralPath $asset.path).Length
            $uploaded = Invoke-Api POST ($uploadBase + '?name=' + [Uri]::EscapeDataString($name)) $asset.path $asset.type
            if ($uploaded.name -cne $name -or $uploaded.state -ne 'uploaded' -or [long]$uploaded.size -ne $size) { throw "Uploaded asset $name was not accepted as sent (name '$($uploaded.name)', state '$($uploaded.state)', size $($uploaded.size))." }
            if ($uploaded.digest) {
                if ($uploaded.digest -cne "sha256:$($asset.sha256)") { throw "Uploaded asset $name has digest $($uploaded.digest), expected sha256:$($asset.sha256)." }
                Write-Host "Uploaded $name; GitHub digest matches sha256:$($asset.sha256)."
            } else {
                Write-Host "Uploaded $name; GitHub returned no digest, so only name, size ($size bytes) and state were checked."
            }
        }
        $listed = @(Invoke-Api GET "$api/releases/$releaseId/assets?per_page=100")
        if (-not (Test-SameNames @($listed | ForEach-Object name) $assetNames)) { throw "Draft $releaseId does not hold exactly the expected assets: $($assetNames -join ', ')." }
        $tagCommit = Get-TagCommit
        if ($tagCommit -and $tagCommit -ne $Commit) { throw "Tag $tag was created at $tagCommit while the draft was prepared." }
        $others = @(Get-TagReleases | Where-Object { [long]$_.id -ne $releaseId })
        if ($others.Count) { throw "Another release for $tag appeared while the draft was prepared." }
        $result = Invoke-Api PATCH "$api/releases/$releaseId" (Write-Body ([ordered]@{ draft = $false; make_latest = $makeLatest }))
        $isPublished = $true
        if ($result.draft -ne $false) { throw "Release $releaseId is still a draft after publishing." }
    } catch {
        if (-not $isPublished) { Remove-OwnDraft $releaseId }
        throw
    }
    # --- Published: confirm, but never delete or edit a published release. ---
    $final = Invoke-Api GET "$api/releases/$releaseId"
    $tagCommit = Get-TagCommit
    if ($final.draft -ne $false -or $final.tag_name -cne $tag -or $tagCommit -ne $Commit) { throw "Release $releaseId was published, but tag $tag resolves to '$tagCommit' instead of $Commit; review it manually." }
    Write-Host "Published $tag at $Commit (prerelease=$prerelease): $($final.html_url)"
} finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
