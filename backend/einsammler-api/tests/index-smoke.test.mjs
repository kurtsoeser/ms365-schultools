import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import test from 'node:test';

const require = createRequire(import.meta.url);

test('zentrale Azure-Functions-Registrierung lädt ohne externen Aufruf', () => {
  assert.doesNotThrow(() => require('../src/index.js'));
});
