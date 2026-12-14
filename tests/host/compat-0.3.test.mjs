import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

import { apply } from '../../index.js';

test('registers the Host routes as authenticated WebServer routes', () => {
  let registration;
  const ctx = {
    effect(run) {
      run();
    },
    webServer: {
      register(options) {
        registration = options;
      },
    },
  };

  apply(ctx);

  assert.equal(registration?.kind, 'prefix');
  assert.equal(registration?.path, '/excel-edit/api');
  assert.equal(registration?.auth, 'required');
  assert.equal(typeof registration?.handler, 'function');
});

test('declares the DSH 0.3 prerelease as its compatibility floor', () => {
  const pkg = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8'));
  assert.equal(pkg.engines?.dsh, '^0.3.0-rc.2');
});
