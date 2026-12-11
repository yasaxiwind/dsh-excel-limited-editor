import test from 'node:test';
import assert from 'node:assert/strict';

import { runPython } from '../../index.js';

test('runPython survives an interpreter that exits before reading stdin', async () => {
  const previous = process.env.DSH_EXCEL_EDITOR_PYTHON;
  // Node parses the .py path as JavaScript, fails immediately and closes stdin;
  // the large payload then hits the pipe EPIPE path that used to crash the Host.
  process.env.DSH_EXCEL_EDITOR_PYTHON = process.execPath;
  try {
    const payload = JSON.stringify({
      edits: [{ sheet: 'Data', ref: 'A1', text: 'x'.repeat(2 * 1024 * 1024), kind: 'text' }],
    });
    await assert.rejects(
      () => runPython('save', 'ignored.xlsx', payload),
      error => error.code === 'python-failed' || error.code === 'python-missing',
    );
  } finally {
    if (previous === undefined) delete process.env.DSH_EXCEL_EDITOR_PYTHON;
    else process.env.DSH_EXCEL_EDITOR_PYTHON = previous;
  }
});
