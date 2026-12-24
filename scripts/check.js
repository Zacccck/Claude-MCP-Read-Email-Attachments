// Finds the small contradictions that creep into a project over time: version numbers,
// tool lists, settings and links that no longer fit together. Run by `npm run check`.

import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { listTools } from './list-tools.js';

const root = fileURLToPath(new URL('..', import.meta.url));
const read = (file) => readFileSync(join(root, file), 'utf8');
const json = (file) => JSON.parse(read(file));
const problems = [];
const check = (fine, problem) => fine || problems.push(problem);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

const pack = json('package.json');
const lock = json('package-lock.json');
const manifest = json('manifest.json');
const server = json('server.json');
const tools = await listTools();

// ---- one version everywhere ----

check(lock.version === pack.version && lock.packages[''].version === pack.version, 'package-lock.json has another version than package.json: run `npm install`');
check(manifest.version === pack.version, 'manifest.json has another version than package.json');
check(server.version === pack.version, 'server.json has another version than package.json');
for (const { identifier } of server.packages) check(identifier.includes(`/v${pack.version}/`), 'server.json points to the file of another version');
check(read('CHANGELOG.md').includes(`## ${pack.version} `), `CHANGELOG.md says nothing about ${pack.version}`);
for (const [name, version] of Object.entries({ ...pack.dependencies, ...pack.devDependencies })) check(/^\d|^https:/.test(version), `package.json: ${name} has no exact version`);

// ---- the tools ----

const names = tools.map((tool) => tool.name);
check(same(manifest.tools, tools.map(({ name, title }) => ({ name, description: title }))), `manifest.json lists other tools than the program has. It should be:\n${JSON.stringify(tools.map(({ name, title }) => ({ name, description: title })), null, 2)}`);
for (const name of names) check(read('README.md').includes(`\`${name}\``), `README.md does not name the tool ${name}`);

// ---- the settings ----

const inCode = new Set([...read('src/config.js').matchAll(/\b(?:get|flag)\('(M365_[A-Z_]+)'/g)].map((match) => match[1]));
const inManifest = Object.keys(manifest.server.mcp_config.env);
for (const [name, value] of Object.entries(manifest.server.mcp_config.env)) {
  check(inCode.has(name), `manifest.json passes ${name}, which the program does not know`);
  check(manifest.user_config[/^\$\{user_config\.(\w+)\}$/.exec(value)?.[1]], `manifest.json: ${name} belongs to no field of the form`);
}
check(inManifest.length === Object.keys(manifest.user_config).length, 'manifest.json: a field of the form is not passed to the program');
for (const name of inCode) for (const file of ['docs/other-ways-to-install.md', '.env.example']) check(read(file).includes(name), `${file} does not explain ${name}`);

// ---- links between the files of this project ----

const skip = new Set(['node_modules', 'build', '.git']);
const pages = readdirSync(root, { recursive: true }).filter((file) => file.endsWith('.md') && !skip.has(file.split(/[\\/]/)[0]));
/** The name GitHub gives to a heading. */
const anchor = (heading) => heading.trim().toLowerCase().replace(/[^\p{L}\p{N}\s_-]/gu, '').replace(/\s/g, '-');
const anchorsOf = (file) => new Set([...read(file).matchAll(/^#{1,6} (.+)$/gm)].map((match) => anchor(match[1])));
for (const page of pages) {
  for (const [, link] of read(page).matchAll(/\]\(([^)\s]+)\)/g)) {
    if (/^[a-z]+:/.test(link)) continue;
    const [path, hash] = link.split('#');
    const target = path ? relative(root, join(root, dirname(page), path)) : page;
    if (target.startsWith('..')) continue; // a page of GitHub, such as ../../releases
    check(existsSync(join(root, target)), `${page}: there is no ${target}`);
    if (hash && target.endsWith('.md') && existsSync(join(root, target))) check(anchorsOf(target).has(hash), `${page}: ${target} has no part #${hash}`);
  }
}
for (const [, file] of read('src/auth/messages.js').matchAll(/\$\{DOCS\}\/([\w-]+\.md)/g)) check(existsSync(join(root, 'docs', file)), `the program links to docs/${file}, which does not exist`);

if (problems.length) {
  console.error(problems.map((problem) => `- ${problem}`).join('\n'));
  process.exitCode = 1;
} else console.log(`Everything fits together: version ${pack.version}, ${tools.length} tools, ${inCode.size} settings, ${pages.length} pages.`);
