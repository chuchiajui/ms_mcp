# Manual, local-only release candidate packaging. NEVER uses GitHub Actions.
[CmdletBinding()]
param([switch]$ManualAcceptanceCompleted)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if (-not $ManualAcceptanceCompleted) {
    throw 'Complete docs/LOCAL_ACCEPTANCE.md first. Supply -ManualAcceptanceCompleted only after all checks pass.'
}
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if (Test-Path (Join-Path $root '.github/workflows')) {
    throw 'GitHub Actions are prohibited.'
}
if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    throw 'Python 3 is required for the MCP smoke test before packaging.'
}
& (Join-Path $PSScriptRoot 'verify.ps1')
if ($LASTEXITCODE -ne 0) { throw 'Verification failed' }
$project = Join-Path $root 'src/MSMCP/MSMCP.csproj'
$dest = Join-Path $root 'dist/msmcp-win-x64'
New-Item -ItemType Directory -Force -Path $dest | Out-Null
& dotnet publish $project -c Release -r win-x64 --self-contained false /p:PublishSingleFile=true /p:PublishTrimmed=false --nologo -o $dest
if ($LASTEXITCODE -ne 0) { throw 'Publish failed' }
$archive = Join-Path $root 'dist/msmcp-v1.0.0-rc.1-win-x64.zip'
if (Test-Path $archive) { Remove-Item $archive -Force }
Compress-Archive -Path (Join-Path $dest '*') -DestinationPath $archive
$sha = Get-FileHash $archive -Algorithm SHA256
Write-Host "LOCAL PACKAGE: $archive"
Write-Host "SHA256: $($sha.Hash)"
Write-Warning 'Not signed. Use only on trusted desktops. Do not upload stable v1.0.0 binary without actual Office acceptance.'
