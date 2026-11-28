param([string]$Output = 'artifacts/publish/win-x64', [string]$Zip = 'artifacts/folira-m0-win-x64.zip')
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Push-Location $repo
try {
    & (Join-Path $PSScriptRoot 'build.ps1') -Output $Output
    if ($LASTEXITCODE) { throw 'Build failed' }
    Compress-Archive -Path (Join-Path $Output '*') -DestinationPath $Zip -Force
    $hash = (Get-FileHash $Zip -Algorithm SHA256).Hash
    ($hash + '  ' + [IO.Path]::GetFileName($Zip)) | Set-Content ($Zip + '.sha256')
    Write-Host "SHA256 $hash"
} finally { Pop-Location }
