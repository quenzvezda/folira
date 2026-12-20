param([Parameter(Mandatory)][string]$Manifest, [Parameter(Mandatory)][string]$Zip, [Parameter(Mandatory)][string]$Repository, [Parameter(Mandatory)][string]$Output)
# Writes the release notes for a portable ZIP built and verified by CI. Facts come from the
# build manifest and the package checksum; nothing here runs the product. The verification scope it
# states holds for the CI flow in .github/workflows/ci.yml, which packages the verified build output.
$ErrorActionPreference = 'Stop'
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
$manifestPath = [IO.Path]::GetFullPath($Manifest, $callerLocation)
$archive = [IO.Path]::GetFullPath($Zip, $callerLocation)
$target = [IO.Path]::GetFullPath($Output, $callerLocation)
if (Test-Path -LiteralPath $target) { throw 'Release notes output must be absent.' }
if ($Repository -notmatch '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$') { throw "Invalid repository: $Repository" }
$build = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
if ($build.sourceCommit -notmatch '^[0-9a-f]{40}$') { throw 'build-manifest.json has no full source commit.' }
if ($build.sourceDirty -ne $false) { throw 'Release notes are written only for a build of a clean commit.' }
$line = (Get-Content -LiteralPath ($archive + '.sha256') -Raw).Trim()
if ($line -notmatch '^([a-f0-9]{64})  (.+)$' -or $Matches[2] -ne [IO.Path]::GetFileName($archive)) { throw 'Expected a SHA256 checksum line naming the package.' }
$hash = $Matches[1]
if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) { throw 'Package SHA256 mismatch.' }
$name = [IO.Path]::GetFileName($archive)
$commit = $build.sourceCommit
$install = "https://github.com/$Repository/blob/$commit/docs/INSTALL.md"
$validation = "https://github.com/$Repository/blob/$commit/docs/VALIDATION.md"
$kind = if ([string]$build.version -match '-') { 'preview' } else { 'build' }
$notes = @"
Folira $($build.version) for Windows x64: an unsigned $kind built by GitHub Actions from commit $commit.

**Download:** ``$name`` is the self-contained portable ZIP (bundled .NET runtime $($build.runtimeVersion)). ``$name.sha256`` holds its SHA256 checksum:

``````
$hash  $name
``````

**Verification scope.** CI ran the direct-only ``scripts/verify.ps1`` checks against the exact files in this ZIP on a GitHub-hosted Windows runner, without Office checks. Native Office features, clean-host behavior and MCP client compatibility were not verified by CI; see [validation status]($validation) for what has been checked elsewhere and what is pending.

**Not included.** The Windows installer and desktop companion are not part of this release because their install, upgrade and uninstall checks have not been validated.

**Verify and install.** Follow the [installation guide]($install) to check the checksum before extracting. A checksum downloaded from this same release page detects a corrupted or incomplete download; it does not protect against a compromised release or account, and the executable carries no publisher signature.
"@
[IO.File]::WriteAllText($target, $notes.Replace("`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))
Write-Host "Release notes: $target"
