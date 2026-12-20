# Dot-sourced by package.ps1 and build-installer.ps1: checks shared by every script that ships an
# existing build.ps1 product output as is.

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
