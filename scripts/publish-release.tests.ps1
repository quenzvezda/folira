# Tests scripts/publish-release.ps1 against an in-memory fake of the GitHub API.
# Run: pwsh -NoProfile -File scripts/publish-release.tests.ps1
# The real gh CLI is never used: the fake is injected, and as a guard PATH starts with a gh.cmd shim
# that records any call and fails, GH_TOKEN is a dummy value and GH_HOST an invalid host.
$ErrorActionPreference = 'Stop'
$publish = Join-Path $PSScriptRoot 'publish-release.ps1'
$root = Join-Path ([IO.Path]::GetTempPath()) ('folira-release-tests-' + [guid]::NewGuid().ToString('N'))
$repository = 'example/folira'
$commitA = 'a' * 40
$commitB = 'b' * 40
$saved = @{ PATH = $env:PATH; GH_TOKEN = $env:GH_TOKEN; GH_HOST = $env:GH_HOST; GITHUB_TOKEN = $env:GITHUB_TOKEN; GH_ENTERPRISE_TOKEN = $env:GH_ENTERPRISE_TOKEN }
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function New-Package([string]$Name, [string]$Version, [string]$Commit, [switch]$BadChecksum, [string]$ManifestCommit = '', [switch]$NoSetup, [switch]$BadSetupChecksum, [switch]$SetupNotExecutable) {
    $directory = Join-Path $root "packages/$Name"
    New-Item -ItemType Directory $directory | Out-Null
    $zipName = "folira-$Version-win-x64.zip"
    $zipPath = Join-Path $directory $zipName
    $zip = [IO.Compression.ZipFile]::Open($zipPath, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $manifest = [ordered]@{ product = 'Folira MCP'; version = $Version; sourceCommit = $(if ($ManifestCommit) { $ManifestCommit } else { $Commit }); sourceDirty = $false; runtimeVersion = '10.0.15' } | ConvertTo-Json
        foreach ($item in @(@('build-manifest.json', $manifest), @('folira.exe', 'not a real executable'))) {
            $writer = [IO.StreamWriter]::new($zip.CreateEntry($item[0]).Open())
            try { $writer.Write($item[1]) } finally { $writer.Dispose() }
        }
    } finally { $zip.Dispose() }
    $hash = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($BadChecksum) { $hash = 'f' * 64 }
    [IO.File]::WriteAllText("$zipPath.sha256", "$hash  $zipName`n")
    if (-not $NoSetup) {
        # Not a real installer: only the executable signature the script checks, then filler.
        $setupName = "Folira-Setup-$Version-win-x64.exe"
        $setupPath = Join-Path $directory $setupName
        [IO.File]::WriteAllText($setupPath, $(if ($SetupNotExecutable) { 'not an executable' } else { "MZ fake setup for $Version" }))
        $setupHash = (Get-FileHash -LiteralPath $setupPath -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($BadSetupChecksum) { $setupHash = 'e' * 64 }
        [IO.File]::WriteAllText("$setupPath.sha256", "$setupHash  $setupName`n")
    }
    [IO.File]::WriteAllText((Join-Path $directory 'release-notes.md'), "Notes for $Version`n")
    $directory
}

# Fake gh: routes 'gh api' calls to an in-memory repository and records every call.
function New-FakeGitHub([hashtable]$Options = @{}) {
    $state = @{ Calls = [Collections.Generic.List[object]]::new(); Releases = [Collections.Generic.List[hashtable]]::new(); Tags = @{}; TagObjects = @{}; NextId = 100; Uploads = 0; Options = $Options; Unexpected = [Collections.Generic.List[string]]::new() }
    $gh = {
        param([string[]]$Arguments)
        $prefix = 'repos/example/folira'
        function Reply($Value) { [pscustomobject]@{ ExitCode = 0; Output = $(if ($null -eq $Value) { '' } else { ConvertTo-Json -InputObject $Value -Depth 6 }) } }
        function Fail { [pscustomobject]@{ ExitCode = 1; Output = '' } }
        function Summary($r) { [ordered]@{ id = $r.id; tag_name = $r.tag_name; draft = $r.draft; prerelease = $r.prerelease; html_url = "https://example.invalid/releases/$($r.id)"; upload_url = "https://uploads.github.com/$prefix/releases/$($r.id)/assets{?name,label}" } }
        if ($Arguments[0] -ne 'api') { $state.Unexpected.Add("non-api call: $($Arguments -join ' ')"); return Fail }
        $method = 'GET'; $path = $null; $inputFile = $null; $headers = @()
        for ($i = 1; $i -lt $Arguments.Count; $i++) {
            switch -CaseSensitive ($Arguments[$i]) {
                '--method' { $method = $Arguments[++$i] }
                '-H' { $headers += $Arguments[++$i] }
                '--input' { $inputFile = $Arguments[++$i] }
                default { if ($path) { $state.Unexpected.Add("extra argument $_") }; $path = $_ }
            }
        }
        $call = [ordered]@{ Method = $method; Path = $path; Headers = $headers; Body = $null; Sha256 = $null }
        if ($inputFile) {
            $call.Sha256 = (Get-FileHash -LiteralPath $inputFile -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($inputFile.EndsWith('.json')) { $call.Body = Get-Content -LiteralPath $inputFile -Raw | ConvertFrom-Json }
        }
        $state.Calls.Add([pscustomobject]$call)
        $release = { param($id) $state.Releases | Where-Object { $_.id -eq [long]$id } | Select-Object -First 1 }
        if ($method -eq 'GET' -and $path -match "^$prefix/git/matching-refs/tags/(.+)$") {
            $wanted = $Matches[1]
            return Reply @(@($state.Tags.Keys | Where-Object { $_.StartsWith($wanted, [StringComparison]::Ordinal) } | Sort-Object) | ForEach-Object { [ordered]@{ ref = "refs/tags/$_"; object = $state.Tags[$_] } })
        }
        if ($method -eq 'GET' -and $path -match "^$prefix/git/tags/([0-9a-f]+)$") { return Reply ([ordered]@{ object = $state.TagObjects[$Matches[1]] }) }
        if ($method -eq 'GET' -and $path -match "^$prefix/releases\?per_page=100&page=(\d+)$") {
            if ($Matches[1] -ne '1') { return Reply @() }
            return Reply @($state.Releases | ForEach-Object { Summary $_ })
        }
        if ($method -eq 'POST' -and $path -ceq "$prefix/releases") {
            if ($state.Options.FailCreate) { return Fail }
            $id = $state.NextId++
            $state.Releases.Add(@{ id = $id; tag_name = $call.Body.tag_name; target = $call.Body.target_commitish; draft = $true; prerelease = $call.Body.prerelease; assets = [Collections.Generic.List[object]]::new() })
            return Reply (Summary (& $release $id))
        }
        if ($method -eq 'POST' -and $path -match '^https://uploads\.github\.com/repos/example/folira/releases/(\d+)/assets\?name=(.+)$') {
            $target = & $release $Matches[1]; $name = [Uri]::UnescapeDataString($Matches[2])
            $state.Uploads++
            if ($state.Options.FailUpload -eq $state.Uploads -or -not $target) { return Fail }
            # BadDigest: $true for every asset, or the name of one asset.
            $badDigest = ($state.Options.BadDigest -is [bool] -and $state.Options.BadDigest) -or ($state.Options.BadDigest -is [string] -and $state.Options.BadDigest -ceq $name)
            $digest = if ($state.Options.NoDigest) { $null } elseif ($badDigest) { 'sha256:' + ('0' * 64) } else { "sha256:$($call.Sha256)" }
            $asset = [ordered]@{ name = $name; size = (Get-Item -LiteralPath $inputFile).Length; state = 'uploaded'; digest = $digest }
            $target.assets.Add($asset)
            return Reply $asset
        }
        if ($method -eq 'GET' -and $path -match "^$prefix/releases/(\d+)/assets\?per_page=100$") {
            if ($state.Options.TagRace) { $state.Tags[$state.Options.TagRace] = [ordered]@{ type = 'commit'; sha = 'c' * 40 } }
            return Reply @((& $release $Matches[1]).assets)
        }
        if ($path -match "^$prefix/releases/(\d+)$") {
            $target = & $release $Matches[1]
            if (-not $target) { return Fail }
            if ($method -eq 'GET') { return Reply (Summary $target) }
            if ($method -eq 'PATCH') {
                if ($call.Body.draft -eq $false) {
                    $target.draft = $false
                    if (-not $state.Tags.ContainsKey($target.tag_name)) { $state.Tags[$target.tag_name] = [ordered]@{ type = 'commit'; sha = $target.target } }
                }
                return Reply (Summary $target)
            }
            if ($method -eq 'DELETE') { [void]$state.Releases.Remove($target); return Reply $null }
        }
        $state.Unexpected.Add("$method $path")
        return Fail
    }.GetNewClosure()
    @{ State = $state; Gh = $gh }
}

function Invoke-Publish([string]$Package, [string]$Version, [string]$Commit, $Fake) {
    $log = [Collections.Generic.List[string]]::new(); $failure = $null
    try { & $publish -PackageDirectory $Package -Version $Version -Commit $Commit -Repository $repository -Gh $Fake.Gh *>&1 | ForEach-Object { $log.Add([string]$_) } }
    catch { $failure = $_.Exception.Message }
    $unexpected.AddRange([string[]]@($Fake.State.Unexpected))
    [pscustomobject]@{ Log = $log -join "`n"; Error = $failure; Calls = @($Fake.State.Calls); Writes = @($Fake.State.Calls | Where-Object Method -NE 'GET') }
}

function Assert([bool]$Condition, [string]$Message) { if (-not $Condition) { throw "Assertion failed: $Message" } }
function Get-WriteShape($Result) { @($Result.Writes | ForEach-Object { if ($_.Path -like 'https://uploads.github.com/*') { 'UPLOAD ' + ($_.Path -replace '^.*\?name=', '') } else { "$($_.Method) " + ($_.Path -replace '^repos/example/folira/', '') } }) -join ' | ' }

$results = [ordered]@{}
$unexpected = [Collections.Generic.List[string]]::new()
function Test-Case([string]$Name, [scriptblock]$Body) {
    try { & $Body; $results[$Name] = 'PASS'; Write-Host "PASS  $Name" }
    catch { $results[$Name] = "FAIL: $($_.Exception.Message)"; Write-Host "FAIL  $Name - $($_.Exception.Message)" }
}

New-Item -ItemType Directory $root | Out-Null
try {
    $shim = Join-Path $root 'shim'
    New-Item -ItemType Directory $shim | Out-Null
    $marker = Join-Path $root 'real-gh-called.txt'
    [IO.File]::WriteAllText((Join-Path $shim 'gh.cmd'), "@echo %*>> `"$marker`"`r`n@exit /b 97`r`n")
    $env:PATH = "$shim;$env:PATH"; $env:GH_TOKEN = 'dummy-token-for-tests'; $env:GH_HOST = 'gh-host.invalid'
    Remove-Item Env:GITHUB_TOKEN, Env:GH_ENTERPRISE_TOKEN -ErrorAction SilentlyContinue
    $resolved = (Get-Command gh -CommandType Application | Select-Object -First 1).Source
    if ($resolved -ne (Join-Path $shim 'gh.cmd')) { throw "Guard failed: gh resolves to $resolved instead of the shim." }
    $pre = '0.1.0-preview.7'; $preTag = "v$pre"

    Test-Case 'publishes a new prerelease: draft, uploads, re-check, publish' {
        $fake = New-FakeGitHub; $package = New-Package new $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ((Get-WriteShape $r) -ceq "POST releases | UPLOAD folira-$pre-win-x64.zip | UPLOAD folira-$pre-win-x64.zip.sha256 | UPLOAD Folira-Setup-$pre-win-x64.exe | UPLOAD Folira-Setup-$pre-win-x64.exe.sha256 | PATCH releases/100") "write order was $(Get-WriteShape $r)"
        $create = $r.Writes[0].Body
        Assert ($create.tag_name -ceq $preTag -and $create.target_commitish -ceq $commitA -and $create.draft -eq $true -and $create.prerelease -eq $true -and $create.make_latest -ceq 'false') 'create payload'
        Assert ($create.body -ceq "Notes for $pre`n") 'release body is the notes file'
        Assert ($r.Writes[1].Sha256 -ceq (Get-FileHash (Join-Path $package "folira-$pre-win-x64.zip")).Hash.ToLowerInvariant()) 'zip bytes uploaded'
        Assert ($r.Writes[1].Headers -contains 'Content-Type: application/zip') 'zip content type'
        Assert ($r.Writes[3].Sha256 -ceq (Get-FileHash (Join-Path $package "Folira-Setup-$pre-win-x64.exe")).Hash.ToLowerInvariant()) 'setup bytes uploaded'
        Assert ($r.Writes[3].Headers -contains 'Content-Type: application/octet-stream') 'setup content type'
        Assert ($r.Writes[4].Sha256 -ceq (Get-FileHash (Join-Path $package "Folira-Setup-$pre-win-x64.exe.sha256")).Hash.ToLowerInvariant() -and $r.Writes[4].Headers -contains 'Content-Type: text/plain') 'setup checksum uploaded'
        Assert ($r.Writes[5].Body.draft -eq $false -and $r.Writes[5].Body.make_latest -ceq 'false') 'publish payload'
        Assert (@($fake.State.Releases[0].assets).Count -eq 4) 'four assets on the release'
        $patchIndex = [array]::IndexOf($r.Calls, $r.Writes[5])
        $lastTagCheck = [array]::LastIndexOf([object[]]@($r.Calls | ForEach-Object { $_.Path -like '*matching-refs*' }), $true)
        $lastUpload = [array]::IndexOf($r.Calls, $r.Writes[4])
        Assert ($lastTagCheck -gt $patchIndex) 'tag confirmed after publishing'
        Assert (@($r.Calls[($lastUpload + 1)..($patchIndex - 1)] | Where-Object Path -like '*matching-refs*').Count -eq 1) 'tag re-checked between uploads and publishing'
        Assert ($fake.State.Tags[$preTag].sha -ceq $commitA -and $fake.State.Releases[0].draft -eq $false) 'release published at commit'
        Assert (([regex]::Matches($r.Log, 'GitHub digest matches')).Count -eq 4) 'every uploaded digest compared'
    }

    Test-Case 'rerun after a successful publish: no writes, already released' {
        $fake = New-FakeGitHub; $package = New-Package rerun $pre $commitA
        $first = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $first.Error) "first run failed: $($first.Error)"
        $fake.State.Calls.Clear()
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ($r.Writes.Count -eq 0) "writes: $(Get-WriteShape $r)"
        Assert ($r.Log -match 'already released') 'logs already released'
        Assert ($fake.State.Releases.Count -eq 1 -and @($fake.State.Releases[0].assets).Count -eq 4) 'release and assets unchanged'
    }

    Test-Case 'stable version is published as latest, not prerelease' {
        $fake = New-FakeGitHub; $package = New-Package stable '0.2.0' $commitA
        $r = Invoke-Publish $package '0.2.0' $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ($r.Writes[0].Body.prerelease -eq $false -and $r.Writes[0].Body.make_latest -ceq 'true') 'stable flags'
    }

    Test-Case 'existing release at the same commit: no writes, already released' {
        $fake = New-FakeGitHub; $package = New-Package same $pre $commitA
        $fake.State.Tags[$preTag] = [ordered]@{ type = 'commit'; sha = $commitA }
        $fake.State.Releases.Add(@{ id = 7; tag_name = $preTag; target = $commitA; draft = $false; prerelease = $true; assets = [Collections.Generic.List[object]]::new() })
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ($r.Writes.Count -eq 0) "writes: $(Get-WriteShape $r)"
        Assert ($r.Log -match 'already released') 'logs already released'
    }

    Test-Case 'existing release at the same commit through an annotated tag: no writes' {
        $fake = New-FakeGitHub; $package = New-Package annotated $pre $commitA
        $fake.State.Tags[$preTag] = [ordered]@{ type = 'tag'; sha = 'd' * 40 }
        $fake.State.TagObjects['d' * 40] = [ordered]@{ type = 'commit'; sha = $commitA }
        $fake.State.Releases.Add(@{ id = 7; tag_name = $preTag; target = $commitA; draft = $false; prerelease = $true; assets = [Collections.Generic.List[object]]::new() })
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error -and $r.Writes.Count -eq 0 -and $r.Log -match 'already released') "error '$($r.Error)', writes $(Get-WriteShape $r)"
    }

    Test-Case 'existing release from another commit: no writes, notice, success' {
        $fake = New-FakeGitHub; $package = New-Package other $pre $commitA
        $fake.State.Tags[$preTag] = [ordered]@{ type = 'commit'; sha = $commitB }
        $fake.State.Releases.Add(@{ id = 7; tag_name = $preTag; target = $commitB; draft = $false; prerelease = $true; assets = [Collections.Generic.List[object]]::new() })
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ($r.Writes.Count -eq 0) "writes: $(Get-WriteShape $r)"
        Assert ($r.Log -match '::notice' -and $r.Log -match 'Bump <Version>') 'notice asks for a version bump'
    }

    Test-Case 'tag without release at the same commit: release created on it' {
        $fake = New-FakeGitHub; $package = New-Package tagsame $pre $commitA
        $fake.State.Tags[$preTag] = [ordered]@{ type = 'commit'; sha = $commitA }
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ((Get-WriteShape $r) -like 'POST releases | UPLOAD * | UPLOAD * | UPLOAD * | UPLOAD * | PATCH releases/100') "writes: $(Get-WriteShape $r)"
        Assert ($fake.State.Tags[$preTag].sha -ceq $commitA) 'tag unchanged'
    }

    Test-Case 'tag without release at another commit: fails without writes' {
        $fake = New-FakeGitHub; $package = New-Package tagother $pre $commitA
        $fake.State.Tags[$preTag] = [ordered]@{ type = 'commit'; sha = $commitB }
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'already points to') "error: $($r.Error)"
        Assert ($r.Writes.Count -eq 0) "writes: $(Get-WriteShape $r)"
    }

    Test-Case 'existing draft for the tag: fails without writes' {
        $fake = New-FakeGitHub; $package = New-Package draft $pre $commitA
        $fake.State.Releases.Add(@{ id = 7; tag_name = $preTag; target = $commitA; draft = $true; prerelease = $true; assets = [Collections.Generic.List[object]]::new() })
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'draft release') "error: $($r.Error)"
        Assert ($r.Writes.Count -eq 0) "writes: $(Get-WriteShape $r)"
    }

    Test-Case 'local checksum mismatch: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package badsum $pre $commitA -BadChecksum
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'SHA256 mismatch') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'package built from another commit: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package wrongcommit $pre $commitA -ManifestCommit $commitB
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'not built from') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'missing setup file: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package nosetup $pre $commitA -NoSetup
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'must contain exactly' -and $r.Error -match 'Folira-Setup-') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'setup checksum mismatch: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package badsetupsum $pre $commitA -BadSetupChecksum
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'SHA256 mismatch' -and $r.Error -match 'Folira-Setup-') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'setup checksum naming another file: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package setupname $pre $commitA
        $setup = Join-Path $package "Folira-Setup-$pre-win-x64.exe"
        [IO.File]::WriteAllText("$setup.sha256", (Get-FileHash -LiteralPath $setup).Hash.ToLowerInvariant() + "  Folira-Setup-other-win-x64.exe`n")
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'does not match Folira-Setup-') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'setup file that is not an executable: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package setupnotexe $pre $commitA -SetupNotExecutable
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'not a Windows executable') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'unexpected file in the package directory: fails before any API call' {
        $fake = New-FakeGitHub; $package = New-Package extra $pre $commitA
        [IO.File]::WriteAllText((Join-Path $package 'folira.exe'), 'x')
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'must contain exactly') "error: $($r.Error)"
        Assert ($r.Calls.Count -eq 0) "calls: $($r.Calls.Count)"
    }

    Test-Case 'uploaded digest mismatch: own draft deleted, nothing published' {
        $fake = New-FakeGitHub @{ BadDigest = $true }; $package = New-Package baddigest $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'has digest') "error: $($r.Error)"
        Assert ((Get-WriteShape $r) -ceq "POST releases | UPLOAD folira-$pre-win-x64.zip | DELETE releases/100") "writes: $(Get-WriteShape $r)"
        Assert ($fake.State.Releases.Count -eq 0 -and -not $fake.State.Tags.ContainsKey($preTag)) 'no release or tag left'
    }

    Test-Case 'uploaded setup digest mismatch: own draft deleted, nothing published' {
        $fake = New-FakeGitHub @{ BadDigest = "Folira-Setup-$pre-win-x64.exe" }; $package = New-Package badsetupdigest $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'Folira-Setup-.* has digest') "error: $($r.Error)"
        Assert ((Get-WriteShape $r) -ceq "POST releases | UPLOAD folira-$pre-win-x64.zip | UPLOAD folira-$pre-win-x64.zip.sha256 | UPLOAD Folira-Setup-$pre-win-x64.exe | DELETE releases/100") "writes: $(Get-WriteShape $r)"
        Assert ($fake.State.Releases.Count -eq 0 -and -not $fake.State.Tags.ContainsKey($preTag)) 'no release or tag left'
    }

    Test-Case 'failure in the second upload: own draft deleted, nothing published' {
        $fake = New-FakeGitHub @{ FailUpload = 2 }; $package = New-Package failupload $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'failed with exit code') "error: $($r.Error)"
        Assert ((Get-WriteShape $r) -ceq "POST releases | UPLOAD folira-$pre-win-x64.zip | UPLOAD folira-$pre-win-x64.zip.sha256 | DELETE releases/100") "writes: $(Get-WriteShape $r)"
        Assert ($fake.State.Releases.Count -eq 0) 'draft removed'
    }

    Test-Case 'failure in the last (setup checksum) upload: own draft deleted, nothing published' {
        $fake = New-FakeGitHub @{ FailUpload = 4 }; $package = New-Package failsetupupload $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'failed with exit code') "error: $($r.Error)"
        Assert ((Get-WriteShape $r) -like '* | UPLOAD Folira-Setup-*.exe.sha256 | DELETE releases/100' -and @($r.Writes | Where-Object Method -EQ 'PATCH').Count -eq 0) "writes: $(Get-WriteShape $r)"
        Assert ($fake.State.Releases.Count -eq 0) 'draft removed'
    }

    Test-Case 'tag created elsewhere while drafting: own draft deleted, nothing published' {
        $fake = New-FakeGitHub @{ TagRace = $preTag }; $package = New-Package race $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'was created at') "error: $($r.Error)"
        Assert (@($r.Writes | Where-Object Method -EQ 'PATCH').Count -eq 0 -and (Get-WriteShape $r) -like '* | DELETE releases/100') "writes: $(Get-WriteShape $r)"
    }

    Test-Case 'draft creation fails: no delete, nothing published' {
        $fake = New-FakeGitHub @{ FailCreate = $true }; $package = New-Package failcreate $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert ($r.Error -match 'failed with exit code') "error: $($r.Error)"
        Assert ((Get-WriteShape $r) -ceq 'POST releases') "writes: $(Get-WriteShape $r)"
    }

    Test-Case 'missing asset digest is reported, not passed as verified' {
        $fake = New-FakeGitHub @{ NoDigest = $true }; $package = New-Package nodigest $pre $commitA
        $r = Invoke-Publish $package $pre $commitA $fake
        Assert (-not $r.Error) "unexpected error: $($r.Error)"
        Assert ($r.Log -match 'returned no digest' -and $r.Log -notmatch 'digest matches') 'digest absence logged'
    }

    Test-Case 'invalid version is refused before any API call' {
        $fake = New-FakeGitHub; $package = New-Package badversion $pre $commitA
        $r = Invoke-Publish $package 'v1;rm' $commitA $fake
        Assert ($r.Error -match 'Invalid version' -and $r.Calls.Count -eq 0) "error: $($r.Error)"
    }

    $results['fake: no unexpected gh calls'] = if ($unexpected.Count) { 'FAIL: ' + ($unexpected -join '; ') } else { 'PASS' }
    if (Test-Path -LiteralPath $marker) { $results['guard: real gh never called'] = 'FAIL: ' + (Get-Content -LiteralPath $marker -Raw) } else { $results['guard: real gh never called'] = 'PASS' }
} finally {
    foreach ($key in $saved.Keys) { if ($null -eq $saved[$key]) { Remove-Item "Env:$key" -ErrorAction SilentlyContinue } else { Set-Item "Env:$key" $saved[$key] } }
    Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
}
$failed = @($results.Keys | Where-Object { $results[$_] -ne 'PASS' })
Write-Host "$($results.Count - $failed.Count) passed, $($failed.Count) failed."
if ($failed.Count) { $failed | ForEach-Object { Write-Host "  $_ -> $($results[$_])" }; exit 1 }
