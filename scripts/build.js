// Packs the extension into one file, build/outlook-attachments.mcpb, that works on Mac,
// Windows and Linux. Nothing in it is specific to a system: the readers that are not
// written in JavaScript are WebAssembly.
//
//   npm run build                 for trying it out
//   npm run build -- --release    also writes the fingerprint of the file into server.json

import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { zipSync } from 'fflate';

const root = fileURLToPath(new URL('..', import.meta.url));
const out = join(root, 'build');
const folder = join(out, 'extension');
const inRoot = (...parts) => join(root, ...parts);
const inFolder = (...parts) => join(folder, ...parts);
const readJson = (file) => JSON.parse(readFileSync(file, 'utf8'));
const { version } = readJson(inRoot('package.json'));

rmSync(out, { recursive: true, force: true });
mkdirSync(folder, { recursive: true });

// ---- the program ----

const common = { bundle: true, platform: 'node', target: 'node22', legalComments: 'none', metafile: true, logLevel: 'warning', absWorkingDir: root };
// Older packages expect these names, which a modern module does not have.
const NAMES = [
  "import { createRequire as __createRequire } from 'node:module';",
  "import { fileURLToPath as __toPath } from 'node:url';",
  "import { dirname as __dirnameOf } from 'node:path';",
  'const require = __createRequire(import.meta.url);',
  'const __filename = __toPath(import.meta.url);',
  'const __dirname = __dirnameOf(__filename);',
].join('\n');

const results = await Promise.all([
  // Microsoft's library stays a package of its own, so other local scripts can use it too.
  build({ ...common, entryPoints: [inRoot('server.mjs')], outfile: inFolder('server.mjs'), format: 'esm', external: ['@azure/msal-node'] }),
  build({
    ...common,
    entryPoints: { worker: inRoot('src/read/worker.js') },
    outdir: folder,
    chunkNames: 'reader/[name]-[hash]',
    format: 'esm',
    splitting: true, // each file type is loaded only when it is needed
    banner: { js: NAMES },
  }),
  build({ ...common, entryPoints: [inRoot('node_modules/@azure/msal-node/dist/index.mjs')], outfile: inFolder('node_modules/@azure/msal-node/index.js'), format: 'cjs' }),
]);

const msal = readJson(inRoot('node_modules/@azure/msal-node/package.json'));
writeFileSync(inFolder('node_modules/@azure/msal-node/package.json'), JSON.stringify({ name: msal.name, version: msal.version, license: msal.license, main: 'index.js' }, null, 2));

// ---- the engines and their data, which are files of their own ----

const ENGINES = {
  '@embedpdf/pdfium': [/^dist\/pdfium\.wasm$/],
  '@imagemagick/magick-wasm': [/^dist\/x86\/magick\.wasm$/],
  '7z-wasm': [/^7zz\.wasm$/],
  'tesseract.js-core': [/^tesseract-core-(relaxedsimd-)?lstm\.(js|wasm)$/],
  '@tesseract.js-data/eng': [/^4\.0\.0_best_int\/eng\.traineddata\.gz$/],
};

const filesIn = (start) =>
  readdirSync(start, { withFileTypes: true, recursive: true })
    .filter((item) => item.isFile())
    .map((item) => relative(start, join(item.parentPath, item.name)).split(sep).join('/'));

for (const [name, wanted] of Object.entries(ENGINES)) {
  const from = inRoot('node_modules', name);
  const to = inFolder('node_modules', name);
  const chosen = filesIn(from).filter((file) => wanted.some((rule) => rule.test(file)));
  if (!chosen.length) throw new Error(`${name}: the files of the engine have moved`);
  const { scripts, devDependencies, dependencies, ...facts } = readJson(join(from, 'package.json'));
  mkdirSync(to, { recursive: true });
  writeFileSync(join(to, 'package.json'), JSON.stringify(facts, null, 2));
  for (const file of chosen) {
    mkdirSync(dirname(join(to, file)), { recursive: true });
    cpSync(join(from, file), join(to, file));
  }
}

// ---- the papers ----

const used = new Set(Object.keys(ENGINES));
for (const { metafile } of results) {
  for (const input of Object.keys(metafile.inputs)) {
    const found = /.*node_modules\/((?:@[^/]+\/)?[^/]+)\//.exec(input.split(sep).join('/'));
    if (found) used.add(found[1]);
  }
}
const notices = [...used].sort().map((name) => {
  const from = inRoot('node_modules', name);
  const facts = readJson(join(from, 'package.json'));
  const papers = readdirSync(from).filter((file) => /^(licen[cs]e|copying|notice|third)/i.test(file) && statSync(join(from, file)).isFile());
  const own = inRoot('assets/licenses', `${name.replace('/', '__')}.txt`); // for packages that come without a text
  const texts = [...papers.map((file) => join(from, file)), ...(existsSync(own) ? [own] : [])].map((file) => readFileSync(file, 'utf8'));
  if (!texts.length) throw new Error(`${name}: no license text found. Add one to assets/licenses.`);
  const source = typeof facts.repository === 'string' ? facts.repository : facts.repository?.url ?? facts.homepage ?? '';
  return `${name} ${facts.version}\nLicense: ${facts.license ?? 'see below'}\nSource: ${source}\n\n${texts.map((text) => text.trim()).join('\n\n')}\n`;
});
writeFileSync(inFolder('THIRD-PARTY-NOTICES.txt'), `This extension contains the following packages of other people.\n\n${notices.join(`\n${'='.repeat(78)}\n\n`)}`);

const { name } = readJson(inRoot('manifest.json'));
writeFileSync(inFolder('package.json'), JSON.stringify({ name, version, type: 'module', license: 'MIT' }, null, 2));
for (const file of ['manifest.json', 'LICENSE', 'PRIVACY.md', 'icon.png']) cpSync(inRoot(file), inFolder(file));

// ---- the one file ----

const DATE = new Date(2026, 0, 1); // always the same, so equal contents give an equal file
const entries = Object.fromEntries(filesIn(folder).sort().map((file) => [file, [new Uint8Array(readFileSync(inFolder(file))), { mtime: DATE, level: 9 }]]));
const file = join(out, 'outlook-attachments.mcpb');
writeFileSync(file, zipSync(entries));
const hash = createHash('sha256').update(readFileSync(file)).digest('hex');
writeFileSync(`${file}.sha256`, `${hash}  outlook-attachments.mcpb\n`);

// server.json names the version and the fingerprint of the file. The same source always
// gives the same file, so the fingerprint is known before the release: `--release` writes
// it down, and `--verify` (used on GitHub) makes sure that nothing else was built.
const listing = readFileSync(inRoot('server.json'), 'utf8');
const [option] = process.argv.slice(2);
if (option === '--release') {
  const updated = listing
    .replace(/"version": "[^"]+"/, `"version": "${version}"`)
    .replace(/\/download\/v[^/]+\//, `/download/v${version}/`)
    .replace(/"fileSha256": "[^"]+"/, `"fileSha256": "${hash}"`);
  writeFileSync(inRoot('server.json'), updated);
}
if (option === '--verify' && !listing.includes(hash)) {
  console.error(`server.json has another fingerprint than the file just built (${hash}). Run \`npm run build -- --release\` and commit server.json.`);
  process.exitCode = 1;
}

const megabytes = (size) => `${(size / 1024 / 1024).toFixed(1)} MB`;
console.log(`${relative(root, file)}  ${megabytes(statSync(file).size)}, ${Object.keys(entries).length} files, ${megabytes(Object.values(entries).reduce((sum, [bytes]) => sum + bytes.length, 0))} unpacked`);
console.log(`version ${version}, sha256 ${hash}`);
