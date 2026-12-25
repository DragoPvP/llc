// Packs src/ into one self-contained page: index.html
//   node build.mjs           write index.html
//   node build.mjs --check   fail if index.html is out of date
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const root = path.dirname(fileURLToPath(import.meta.url));
const src = path.join(root, 'src');
const read = f => fs.readFileSync(f, 'utf8');

// Each folder in src/templates is an unzipped Word file. Its leading number is the one engine.js uses.
export function loadTemplates() {
  const tpl = {}, blob = {}, dir = path.join(src, 'templates');
  const walk = d => fs.readdirSync(d, { withFileTypes: true }).flatMap(e => e.isDirectory() ? walk(path.join(d, e.name)) : [path.join(d, e.name)]);
  for (const name of fs.readdirSync(dir).sort()) {
    const base = path.join(dir, name), n = parseInt(name, 10);
    if (!fs.statSync(base).isDirectory() || Number.isNaN(n)) continue;
    const files = walk(base).map(f => path.relative(base, f).split(path.sep).join('/'));
    // Word expects the content types part first
    files.sort((a, b) => (b === '[Content_Types].xml') - (a === '[Content_Types].xml') || (a < b ? -1 : 1));
    tpl[n] = {};
    for (const f of files) {
      const s = read(path.join(base, f)), h = crypto.createHash('sha256').update(s).digest('hex').slice(0, 12);
      blob[h] = s; tpl[n][f] = h; // identical parts are stored once
    }
  }
  return { tpl, blob };
}

export function buildPage() {
  const data = 'globalThis.LLC_DATA=' + JSON.stringify(loadTemplates()).replace(/</g, '\\u003c') + ';';
  return read(path.join(src, 'page.html')).replace('/*DATA*/', () => data).replace('/*ENGINE*/', () => read(path.join(src, 'engine.js')));
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const out = path.join(root, 'index.html'), page = buildPage();
  if (process.argv.includes('--check')) {
    if (!fs.existsSync(out) || read(out) !== page) { console.error('index.html is out of date: run "npm run build"'); process.exit(1); }
    console.log('index.html is up to date');
  } else { fs.writeFileSync(out, page); console.log(`index.html written (${Math.round(page.length / 1024)} KB)`); }
}
