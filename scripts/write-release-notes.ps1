param([Parameter(Mandatory)][string]$Manifest, [Parameter(Mandatory)][string]$Zip, [Parameter(Mandatory)][string]$Setup, [Parameter(Mandatory)][string]$Repository, [Parameter(Mandatory)][string]$Output)
# Writes the release notes for a portable ZIP and Windows installer built and verified by CI. Facts
# come from the build manifest and the checksums; nothing here runs the product or the installer.
# The verification scope it states holds for the CI flow in .github/workflows/ci.yml, which packages
# the verified build output and builds the installer from that same output.
$ErrorActionPreference = 'Stop'
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
$manifestPath = [IO.Path]::GetFullPath($Manifest, $callerLocation)
$target = [IO.Path]::GetFullPath($Output, $callerLocation)
if (Test-Path -LiteralPath $target) { throw 'Release notes output must be absent.' }
if ($Repository -notmatch '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$') { throw "Invalid repository: $Repository" }
$build = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
if ($build.sourceCommit -notmatch '^[0-9a-f]{40}$') { throw 'build-manifest.json has no full source commit.' }
if ($build.sourceDirty -ne $false) { throw 'Release notes are written only for a build of a clean commit.' }

# The checksum line of a download, after checking that it names the file and matches its bytes.
function Get-ChecksumLine([string]$Path) {
    $file = [IO.Path]::GetFullPath($Path, $callerLocation)
    $line = (Get-Content -LiteralPath ($file + '.sha256') -Raw).Trim()
    if ($line -notmatch '^([a-f0-9]{64})  (.+)$' -or $Matches[2] -ne [IO.Path]::GetFileName($file)) { throw "Expected a SHA256 checksum line naming $([IO.Path]::GetFileName($file))." }
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLowerInvariant() -ne $Matches[1]) { throw "SHA256 mismatch: $([IO.Path]::GetFileName($file))." }
    $line
}
$zipLine = Get-ChecksumLine $Zip
$setupLine = Get-ChecksumLine $Setup
$zipName = [IO.Path]::GetFileName($Zip)
$setupName = [IO.Path]::GetFileName($Setup)
if ($zipName -cne "folira-$($build.version)-win-x64.zip" -or $setupName -cne "Folira-Setup-$($build.version)-win-x64.exe") { throw "The downloads are not named for version $($build.version)." }
$commit = $build.sourceCommit
$install = "https://github.com/$Repository/blob/$commit/docs/INSTALL.md"
$validation = "https://github.com/$Repository/blob/$commit/docs/VALIDATION.md"
$kind = if ([string]$build.version -match '-') { 'preview' } else { 'build' }
$notes = @"
Folira $($build.version) for Windows x64: an unsigned $kind built by GitHub Actions from commit $commit.

**Downloads.** Both hold the same engine files and bundle the .NET runtime $($build.runtimeVersion); each has a ``.sha256`` with its SHA256 checksum:

- ``$setupName``: the Windows installer, with the engine and Folira Setup, the desktop companion that enables Folira for each MCP client.
- ``$zipName``: the self-contained portable ZIP, with the engine only.

``````
$setupLine
$zipLine
``````

**Windows installer.** "Install for me only", the default, needs no administrator rights and installs into ``%LOCALAPPDATA%\Programs\Folira``; this per-user mode was piloted on one Windows 11 host. "Install for all users" has not been validated yet. The setup file is unsigned, so Windows SmartScreen may warn about an unknown publisher before it runs. In the per-user mode, running it over an installation made by an earlier Folira installer keeps that installation's client registrations: entries it made, and that are unchanged since, move to the new version. See the [installer section of the installation guide]($install#windows-installer).

**Portable ZIP.** Extract it into a new folder and point an MCP client at ``folira.exe``; it needs no installer, administrator rights or registry changes. See the [installation guide]($install).

**Verification scope.** CI ran the direct-only ``scripts/verify.ps1`` checks on a GitHub-hosted Windows runner, without Office checks, against the exact engine files in both downloads. The installer was built from those files afterwards, and Folira Setup's self-test passed against its staged layout; CI did not install, upgrade or uninstall it. Native Office features, clean-host behavior and MCP client compatibility were not verified by CI; see [validation status]($validation) for what has been checked elsewhere and what is pending.

**Verify before use.** Check a download against its ``.sha256`` before running or extracting it, as the [installation guide]($install) shows. A checksum downloaded from this same release page detects a corrupted or incomplete download; it does not protect against a compromised release or account, and neither file carries a publisher signature.
"@
[IO.File]::WriteAllText($target, $notes.Replace("`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))
Write-Host "Release notes: $target"
