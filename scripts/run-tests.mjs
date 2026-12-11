#!/usr/bin/env node
/**
 * Run the Python test suite with the first interpreter that has pytest:
 * the development virtualenv when present, then `python` / `python3`.
 */
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { join } from 'node:path';

const root = process.cwd();

const nodeTests = spawnSync(process.execPath, ['--test', 'tests/host/*.test.mjs'], {
  cwd: root,
  stdio: 'inherit',
});
if (nodeTests.error) {
  console.error(`run-tests: cannot start node tests: ${nodeTests.error.message}`);
  process.exit(1);
}
if (nodeTests.status !== 0) process.exit(nodeTests.status ?? 1);

const candidates = [
  process.env.DSH_EXCEL_EDITOR_PYTHON,
  join(root, '.venv', 'Scripts', 'python.exe'),
  join(root, '.venv', 'bin', 'python'),
  'python',
  'python3',
].filter(Boolean);

const python = candidates.find(candidate => (candidate.includes('python') && !candidate.startsWith('python')
  ? existsSync(candidate)
  : true)) ?? 'python';

const result = spawnSync(python, ['-m', 'pytest', 'tests', '-p', 'no:cacheprovider', ...process.argv.slice(2)], {
  cwd: root,
  stdio: 'inherit',
  env: { ...process.env, PYTHONDONTWRITEBYTECODE: '1' },
});
if (result.error) {
  console.error(`run-tests: cannot start ${python}: ${result.error.message}`);
  process.exit(1);
}
process.exit(result.status ?? 1);
