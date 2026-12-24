// Unpacks the file for Claude Desktop, the same way on every system:
//   node scripts/unpack.js build/outlook-attachments.mcpb "/tmp/Claude Extensions"

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { unzipSync } from 'fflate';

const [file, folder] = process.argv.slice(2);
const entries = Object.entries(unzipSync(readFileSync(file)));
for (const [name, bytes] of entries) {
  const target = join(folder, name);
  mkdirSync(dirname(target), { recursive: true });
  writeFileSync(target, bytes);
}
console.log(`${entries.length} files in ${resolve(folder)}`);
