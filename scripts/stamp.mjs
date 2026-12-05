// Stamps index.html's module import with a hash of src/calpal.js:
//   import { translate } from './src/calpal.js?v=<hash>';
// Cloudflare rewrites no-cache on .js to a 4h browser max-age, so an unversioned
// URL could pair fresh HTML with a stale module after a deploy. There is no build
// step (the checkout is served as-is), so the stamp is committed; run
// `npm run stamp` after editing src/calpal.js — test/stamp.test.js fails until you do.
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('..', import.meta.url));
export const IMPORT_RE = /(['"])\.\/src\/calpal\.js(?:\?v=[0-9a-f]*)?\1/g;

export function moduleHash() {
  return createHash('sha256').update(readFileSync(`${root}src/calpal.js`)).digest('hex').slice(0, 12);
}

export function stamped(html, hash = moduleHash()) {
  return html.replace(IMPORT_RE, (_, q) => `${q}./src/calpal.js?v=${hash}${q}`);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const file = `${root}index.html`;
  const html = readFileSync(file, 'utf8');
  const next = stamped(html);
  if (next !== html) writeFileSync(file, next);
  console.log(`calpal.js?v=${moduleHash()}`);
}
