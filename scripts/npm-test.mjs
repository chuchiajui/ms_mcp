// Node verification entrypoint: local Windows only for .NET / Word checks.
// Commands preserve exit codes. Only the explicitly authorized one-time manual build on main may run in GitHub Actions; no recurring CI.
import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(fileURLToPath(new URL('..', import.meta.url)));
process.chdir(root);
const sourceOnly = process.argv.includes('--source-only');
const officeChecklist = process.argv.includes('--office-checklist');
if (process.platform !== 'win32' && !sourceOnly) {
  console.error('Full acceptance requires interactive Windows with .NET 10 and desktop Office.');
  console.error('For static-only checks on non-Windows, use: npm run test:source');
  process.exit(2);
}
function invoke(cmd, args) {
  console.log('\n> ' + [cmd, ...args].join(' '));
  const result = spawnSync(cmd, args, { cwd: root, stdio: 'inherit', shell: false,
    windowsHide: false });
  if (result.error) {
    console.error(result.error.message);
    process.exit(127);
  }
  if (result.status !== 0) process.exit(result.status ?? 1);
}
function python() {
  const candidates = process.platform === 'win32'
    ? [['py', ['-3']], ['python', []]]
    : [['python3', []], ['python', []]];
  for (const [cmd, prefix] of candidates) {
    const p = spawnSync(cmd, [...prefix, '--version'], { encoding: 'utf8' });
    if (!p.error && p.status === 0) return [cmd, prefix];
  }
  console.error('Python 3 is required for the source and protocol checks.');
  process.exit(127);
}
if (officeChecklist) {
  console.log('Manual acceptance is mandatory; no automated test can certify live Office interaction.');
  console.log('Follow docs/WORD_LOCAL_ACCEPTANCE.md and docs/LOCAL_ACCEPTANCE.md using safe test files.');
  process.exit(0);
}
if (sourceOnly) {
  const [cmd, p] = python();
  for (const script of [
    'scripts/prepublish_audit.py',
    'scripts/word_static_audit.py',
    'tests/test_word_command_importer.py',
    'tests/test_word_exam.py',
    'tests/test_word_exam_fixtures.py',
    'tests/test_word_gap_contract.py'
  ]) invoke(cmd, [...p, script]);
  console.log('\nStatic source checks passed. NO .NET compile, MCP handshake or Word test was run.');
} else {
  python(); // Do not silently skip MCP protocol smoke if Python is missing.
  invoke('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass',
    '-File', resolve(root, 'scripts/verify.ps1')]);
  console.log('\nLocal build/protocol checks passed. Live Office acceptance is STILL required.');
}
