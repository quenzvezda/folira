param([string]$Binary = 'artifacts/publish/win-x64/folira.exe', [switch]$Office)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Push-Location $repo
try {
    $binaryPath = [IO.Path]::GetFullPath($Binary)
    $output = Join-Path $repo ('artifacts/check-' + [guid]::NewGuid().ToString('N'))
    $native = @(); if ($Office) { $native = @('--office') }
    & $binaryPath foundation-test (Join-Path $output 'foundation')
    if ($LASTEXITCODE) { throw 'Foundation tests failed' }
    & $binaryPath reading-test (Join-Path $output 'reading')
    if ($LASTEXITCODE) { throw 'M2 reading tests failed' }
    & $binaryPath native-test (Join-Path $output "native") @native
    if ($LASTEXITCODE) { throw "M3 native tests failed" }
    & $binaryPath writing-test (Join-Path $output 'writing') @native
    if ($LASTEXITCODE) { throw 'M4 writing tests failed' }
    & $binaryPath render-test (Join-Path $output 'render') @native
    if ($LASTEXITCODE) { throw 'M5 render tests failed' }
    & $binaryPath selftest (Join-Path $output 'smoke') @native
    if ($LASTEXITCODE) { throw 'Smoke test failed' }
    & $binaryPath benchmark (Join-Path $output 'baseline') @native
    if ($LASTEXITCODE) { throw 'Baseline failed' }
    Write-Host "Evidence: $output"
} finally { Pop-Location }
