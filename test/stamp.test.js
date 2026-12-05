import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { moduleHash } from '../scripts/stamp.mjs';

test('index.html imports calpal.js under its current content hash (run `npm run stamp`)', () => {
  const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
  const refs = [...html.matchAll(/\.\/src\/calpal\.js(\?v=[0-9a-f]*)?/g)].map((m) => m[0]);
  assert.ok(refs.length > 0, 'no calpal.js import found');
  for (const ref of refs) assert.equal(ref, `./src/calpal.js?v=${moduleHash()}`);
});
