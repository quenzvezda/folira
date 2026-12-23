param([string]$Binary = 'artifacts/publish/win-x64/folira.exe', [string]$Verifier = '', [switch]$Office)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
# Resolve against the caller's PowerShell location before moving to the repository;
# [IO.Path]::GetFullPath alone would use the process start directory instead.
$callerLocation = (Get-Location -PSProvider FileSystem).ProviderPath
$binaryPath = [IO.Path]::GetFullPath($Binary, $callerLocation)
# -Binary is the product under test. The checks run in folira-verify.exe, which build.ps1
# publishes to '<output>-verification' beside the product; -Verifier overrides that location.
if ($Verifier) { $verifierPath = [IO.Path]::GetFullPath($Verifier, $callerLocation) }
else { $verifierPath = Join-Path ([IO.Path]::GetDirectoryName($binaryPath) + '-verification') 'folira-verify.exe' }
if (-not (Test-Path -LiteralPath $binaryPath -PathType Leaf)) { throw "Product binary not found: $binaryPath" }
if (-not (Test-Path -LiteralPath $verifierPath -PathType Leaf)) { throw "Verification tool not found: $verifierPath. Publish it with scripts/build.ps1 or pass -Verifier." }
# Every check starts the product under test for servers, workers and doctor.
function Invoke-Check { & $verifierPath --product $binaryPath @args }
Push-Location $repo
try {
    $output = Join-Path $repo ('artifacts/check-' + [guid]::NewGuid().ToString('N'))
    $native = @(); if ($Office) { $native = @('--office') }
    Invoke-Check access-test (Join-Path $output 'access')
    if ($LASTEXITCODE) { throw 'Access policy tests failed' }
    Invoke-Check foundation-test (Join-Path $output 'foundation')
    if ($LASTEXITCODE) { throw 'Foundation tests failed' }
    Invoke-Check reading-test (Join-Path $output 'reading')
    if ($LASTEXITCODE) { throw 'M2 reading tests failed' }
    Invoke-Check native-test (Join-Path $output "native") @native
    if ($LASTEXITCODE) { throw "M3 native tests failed" }
    Invoke-Check writing-test (Join-Path $output 'writing') @native
    if ($LASTEXITCODE) { throw 'M4 writing tests failed' }
    Invoke-Check word-test (Join-Path $output 'word') @native
    if ($LASTEXITCODE) { throw 'Word feature tests failed' }
    Invoke-Check reports-test (Join-Path $output 'reports')
    if ($LASTEXITCODE) { throw 'Issue report tests failed' }
    Invoke-Check render-test (Join-Path $output 'render') @native
    if ($LASTEXITCODE) { throw 'M5 render tests failed' }
    Invoke-Check readiness-test (Join-Path $output 'readiness') @native
    if ($LASTEXITCODE) { throw 'M6 readiness tests failed' }
    Invoke-Check hardening-test (Join-Path $output 'hardening') @native
    if ($LASTEXITCODE) { throw 'M6 hardening tests failed' }
    Invoke-Check compact-reading-test (Join-Path $output 'compact-reading')
    if ($LASTEXITCODE) { throw 'Compact reading tests failed' }
    Invoke-Check date-lookup-test (Join-Path $output 'date-lookup')
    if ($LASTEXITCODE) { throw 'Date lookup tests failed' }
    Invoke-Check excel-direct-test (Join-Path $output 'excel-direct')
    if ($LASTEXITCODE) { throw 'Excel direct-processing tests failed' }
    Invoke-Check agent-eval-test (Join-Path $output 'agent-eval')
    if ($LASTEXITCODE) { throw 'Agent evaluation budgets failed' }
    Invoke-Check tabular-test (Join-Path $output 'tabular')
    if ($LASTEXITCODE) { throw 'CSV/TSV tabular tests failed' }
    Invoke-Check legacy-test (Join-Path $output 'legacy') @native
    if ($LASTEXITCODE) { throw 'Macro-enabled and legacy format tests failed' }
    Invoke-Check html-test (Join-Path $output 'html')
    if ($LASTEXITCODE) { throw 'HTML document reading tests failed' }
    Invoke-Check client-registration-test (Join-Path $output 'client-registration')
    if ($LASTEXITCODE) { throw 'Client registration tests failed' }
    Invoke-Check native-output-test (Join-Path $output 'native-output') @native
    if ($LASTEXITCODE) { throw 'Native output tests failed' }
    Invoke-Check restructure-test (Join-Path $output 'restructure') @native
    if ($LASTEXITCODE) { throw 'Restructure tests failed' }
    Invoke-Check excel-edit-test (Join-Path $output 'excel-edit') @native
    if ($LASTEXITCODE) { throw 'Excel editing tests failed' }
    Invoke-Check deep-render-test (Join-Path $output 'deep-render') @native
    if ($LASTEXITCODE) { throw 'Deep render tests failed' }
    Invoke-Check native-read-limit-test (Join-Path $output 'native-read-limit') @native
    if ($LASTEXITCODE) { throw 'Native read limit tests failed' }
    Invoke-Check selftest (Join-Path $output 'smoke') @native
    if ($LASTEXITCODE) { throw 'Smoke test failed' }
    Invoke-Check benchmark (Join-Path $output 'baseline') @native
    if ($LASTEXITCODE) { throw 'Baseline failed' }
    Write-Host "Evidence: $output"
} finally { Pop-Location }
