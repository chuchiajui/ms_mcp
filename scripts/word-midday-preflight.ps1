# Local-only Word exam preparation (no GitHub Actions).
# Run: powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\word-midday-preflight.ps1
param(
    [ValidatePattern('^[A-Za-z0-9_-]{1,60}$')]
    [string]$RunId = 'qualification-001'
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if ($env:GITHUB_ACTIONS -eq 'true') {
    throw 'MSMCP forbids GitHub Actions; run this on your own Windows PC.'
}
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path

function Invoke-Local {
    param([string]$Command, [string[]]$Arguments)
    Write-Host ('> ' + $Command + ' ' + ($Arguments -join ' '))
    & $Command @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw ("Command failed: " + $Command + " (exit code " + $LASTEXITCODE + ")")
    }
}
$npm = Get-Command 'npm.cmd' -ErrorAction SilentlyContinue
$python = Get-Command 'py.exe' -ErrorAction SilentlyContinue
if ($null -eq $python) { $python = Get-Command 'python.exe' -ErrorAction SilentlyContinue }
if ($null -eq $npm -or $null -eq $python) {
    throw 'Install Node.js 22+ and Python 3 before running local Word preflight.'
}
$pyArgs = @()
if ($python.Name -eq 'py.exe') { $pyArgs = @('-3') }

$env:MSMCP_ENABLE_WRITES = '0'
$env:MSMCP_ENABLE_FILE_IO = '0'
$env:MSMCP_ENABLE_PROTECTION = '0'
$env:MSMCP_ENABLE_PRINT = '0'
$env:MSMCP_ENABLE_MAIL_MERGE = '0'

Push-Location $root
try {
    Write-Host 'MSMCP | Local build, source, security and MCP protocol checks'
    Invoke-Local $npm.Source @('test')

    $inventory = Join-Path $root '.word-exam\inventory.json'
    $fixtures = Join-Path $root '.word-exam\fixtures'
    $runDir = Join-Path $root ('.word-exam\runs\' + $RunId)

    Write-Host 'MSMCP | Generate exactly 313 method-specific exam cases'
    Invoke-Local $python.Source ($pyArgs + @(
        'scripts/word_exam.py', 'inventory', '--require-count', '313',
        '--output', $inventory))

    Write-Host 'MSMCP | Generate disposable synthetic DOCX/media/CSV fixtures'
    Invoke-Local $python.Source ($pyArgs + @(
        'scripts/word_exam_fixtures.py', '--out-dir', $fixtures))

    Write-Host 'MSMCP | Initialize exam evidence ledger (all initially NOT RUN)'
    Invoke-Local $python.Source ($pyArgs + @(
        'scripts/word_exam.py', 'init', '--require-count', '313',
        '--run-dir', $runDir))

    Write-Host ''
    Write-Host ('PASS: local preflight and fixture generation. Evidence dir: ' + $runDir)
    Write-Host 'IMPORTANT: This is NOT a live Microsoft Word pass or a stable v1.0 qualification.'
    Write-Host 'Open only disposable synthetic DOCX files in desktop Word and explicitly'
    Write-Host 'allowlist individual paths for the MCP server before any live tools.'
    Write-Host 'Then follow docs/WORD_MIDDAY_CHECKLIST.md and docs/WORD_LOCAL_ACCEPTANCE.md.'
} finally {
    Pop-Location
}
