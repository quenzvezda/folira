# Dot-sourced by build-installer.ps1 and the CI workflow: finds the Inno Setup 6 command-line
# compiler (ISCC.exe) without installing anything.

# Returns @{ Path; Version; Source } for an explicit ISCC.exe, else the first one found through
# Inno Setup's uninstall entries (per user, machine-wide 64-bit and 32-bit views), the default
# per-user and Program Files folders, and PATH. Throws when none is found or the file is not the
# Inno Setup 6 compiler.
function Find-InnoSetupCompiler([string]$Explicit = '') {
    $uninstallKeys = @(
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1',
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1')
    $entries = @(foreach ($key in $uninstallKeys) {
        $item = Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue
        if ($item -and $item.InstallLocation) { [pscustomobject]@{ Key = $key; Folder = [IO.Path]::TrimEndingDirectorySeparator([string]$item.InstallLocation); Version = [string]$item.DisplayVersion } }
    })
    if ($Explicit) {
        if (-not (Test-Path -LiteralPath $Explicit -PathType Leaf)) { throw "ISCC.exe not found at $Explicit." }
        $path = (Get-Item -LiteralPath $Explicit).FullName
        $source = '-Iscc'
    } else {
        $candidates = [Collections.Generic.List[object]]::new()
        foreach ($entry in $entries) { $candidates.Add([pscustomobject]@{ Path = Join-Path $entry.Folder 'ISCC.exe'; Source = "uninstall entry $($entry.Key)" }) }
        foreach ($base in @($(if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA 'Programs' }), ${env:ProgramFiles(x86)}, $env:ProgramFiles)) {
            if ($base) { $candidates.Add([pscustomobject]@{ Path = Join-Path $base 'Inno Setup 6\ISCC.exe'; Source = 'default folder' }) }
        }
        $onPath = Get-Command ISCC.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($onPath) { $candidates.Add([pscustomobject]@{ Path = $onPath.Source; Source = 'PATH' }) }
        $hit = $candidates | Where-Object { Test-Path -LiteralPath $_.Path -PathType Leaf } | Select-Object -First 1
        if (-not $hit) { throw "ISCC.exe (Inno Setup 6) was not found. Looked in: $(@($candidates.Path) -join '; '); PATH has no ISCC.exe. Install Inno Setup 6 or pass -Iscc." }
        $path = (Get-Item -LiteralPath $hit.Path).FullName
        $source = $hit.Source
    }
    # The banner names the major version; ISCC.exe itself carries no file version. ISCC exits 1
    # after printing its usage, so the exit code is reset for callers that check it (a GitHub
    # Actions pwsh step ends with exit $LASTEXITCODE).
    $banner = @(& $path '/?' 2>&1 | ForEach-Object { "$_" })
    $global:LASTEXITCODE = 0
    $title = @($banner | Where-Object { $_ -match '^Inno Setup \d+ Command-Line Compiler' })
    if (-not $title.Count) { throw "$path is not the Inno Setup command-line compiler (it printed: $(($banner | Select-Object -First 2) -join ' / '))." }
    $major = [int]([regex]::Match($title[0], '^Inno Setup (\d+)').Groups[1].Value)
    if ($major -ne 6) { throw "$path is Inno Setup $major; installer/Folira.iss is built with Inno Setup 6." }
    # The exact version: the uninstall entry of that folder, else the uninstaller Inno Setup installed beside it.
    $folder = [IO.Path]::GetDirectoryName($path)
    $version = @($entries | Where-Object { $_.Folder -eq $folder -and $_.Version } | ForEach-Object Version | Select-Object -First 1)[0]
    if (-not $version) {
        $uninstaller = Join-Path $folder 'unins000.exe'
        if (Test-Path -LiteralPath $uninstaller -PathType Leaf) { $version = [string](Get-Item -LiteralPath $uninstaller).VersionInfo.ProductVersion }
    }
    if (-not $version -or $version -eq '0.0.0.0') { $version = "$major (exact version not recorded)" }
    [pscustomobject]@{ Path = $path; Version = $version; Source = $source }
}
