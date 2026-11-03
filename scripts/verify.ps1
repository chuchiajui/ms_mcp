# Windows verification: local-first. One explicitly authorized manual workflow may run source/build/protocol checks; live Word COM still requires the user's desktop.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$project = Join-Path $root 'src/MSMCP/MSMCP.csproj'
$policyChecks = Join-Path $root 'tests/PolicyChecks/PolicyChecks.csproj'
$wordScopeChecks = Join-Path $root 'tests/WordScopeChecks/WordScopeChecks.csproj'

if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
    throw 'Install the .NET 10 SDK to run local verification.'
}

Write-Host 'MSMCP | Windows restore and build'
& dotnet restore $project --nologo
if ($LASTEXITCODE -ne 0) { throw 'dotnet restore failed' }
& dotnet build $project --configuration Release --no-restore --nologo -warnaserror
if ($LASTEXITCODE -ne 0) { throw 'dotnet build failed' }

Write-Host 'MSMCP | Local document allowlist policy tests'
& dotnet run --project $policyChecks --configuration Release --nologo
if ($LASTEXITCODE -ne 0) { throw 'Document policy tests failed' }

Write-Host 'MSMCP | Word post-consent scope and document identity tests'
& dotnet run --project $wordScopeChecks --configuration Release --nologo
if ($LASTEXITCODE -ne 0) { throw 'Word scope checks failed' }

$python = Get-Command python -ErrorAction SilentlyContinue
if ($python) {
    Write-Host 'MSMCP | Local MCP handshake smoke test'
    Write-Host 'MSMCP | Local public-source baseline audit'
    & python (Join-Path $root 'scripts/prepublish_audit.py')
    if ($LASTEXITCODE -ne 0) { throw 'Prepublication audit failed' }
    Write-Host 'MSMCP | Word capability consistency and safety audit'
    & python (Join-Path $root 'scripts/word_static_audit.py')
    if ($LASTEXITCODE -ne 0) { throw 'Word source audit failed' }
    Write-Host 'MSMCP | Word UI command importer fixture'
    & python (Join-Path $root 'tests/test_word_command_importer.py')
    if ($LASTEXITCODE -ne 0) { throw 'Word command importer test failed' }
    Write-Host 'MSMCP | Word comprehensive exam framework tests'
    & python (Join-Path $root 'tests/test_word_exam.py')
    if ($LASTEXITCODE -ne 0) { throw 'Word exam framework tests failed' }
    & python (Join-Path $root 'tests/test_word_exam_fixtures.py')
    if ($LASTEXITCODE -ne 0) { throw 'Word exam fixture tests failed' }
    Write-Host 'MSMCP | Remaining Word backend contract checks'
    & python (Join-Path $root 'tests/test_word_gap_contract.py')
    if ($LASTEXITCODE -ne 0) { throw 'Word backend contract tests failed' }
    & python (Join-Path $root 'scripts/smoke.py')
    if ($LASTEXITCODE -ne 0) { throw 'MCP smoke test failed' }
} else {
    Write-Warning 'Python not found: MCP handshake smoke test skipped. Build alone is not a full validation.'
}

Write-Host 'Done. Test with real Office apps on a Windows desktop before approving.'
