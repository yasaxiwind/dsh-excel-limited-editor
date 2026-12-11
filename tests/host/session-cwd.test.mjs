import test from 'node:test';
import assert from 'node:assert/strict';

import { sessionCwdOf } from '../../index.js';

test('rejects an unknown session id instead of using the default workspace', async () => {
  const ctx = { get: name => (name === 'sessions' ? { get: () => undefined } : undefined) };
  await assert.rejects(
    () => sessionCwdOf(ctx, 'missing'),
    error => error.code === 'unknown-session' && error.status === 400,
  );
});

test('uses the working directory service for a known session', async () => {
  const session = { header: { cwd: 'C:/fallback' } };
  const ctx = {
    get: name => {
      if (name === 'sessions') return { get: () => session };
      if (name === 'workingDirectory') return { get: () => 'C:/ws', defaultDirectory: 'C:/default' };
      return undefined;
    },
  };
  assert.equal(await sessionCwdOf(ctx, 'session-1'), 'C:/ws');
});

test('falls back to the default directory when the sessions service is absent', async () => {
  const ctx = { get: name => (name === 'workingDirectory' ? { defaultDirectory: 'C:/default' } : undefined) };
  assert.equal(await sessionCwdOf(ctx, 'whatever'), 'C:/default');
});
