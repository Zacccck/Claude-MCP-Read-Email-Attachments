import { test } from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';
import { LIMITS } from '../../src/parse/limits.js';
import { parseBytes, zip, buildDocx } from '../support/office-build.js';
import { buildEml } from '../support/mail-build.js';
import { sevenZipCreate, buildRar, buildTar, handZip } from '../support/archive-build.js';

test('zip: list with paths, previews, junk skipped, an email inside', async () => {
  const eml = buildEml({ text: 'See the attached reports.', attachments: [{ name: 'reports.zip', type: 'application/zip', data: zip({ 'q3/summary.csv': 'region,total\nNorth,10\n' }) }] });
  const bytes = zip({ 'mail/update.eml': eml, 'readme.txt': 'Read me first.', '__MACOSX/._readme.txt': 'junk', '.DS_Store': 'junk', 'empty/': '' });
  const part = await parseBytes(bytes, 'bundle.zip');
  assert.equal(part.kind, 'zip');
  assert.match(part.text, /^ZIP archive "bundle\.zip" with files \(2\):\n1\. mail\/update\.eml \(.+\)\n2\. readme\.txt \(14 bytes\)\nTo read one file in full, pass its path exactly as listed above\./);
  assert.match(part.text, /===== mail\/update\.eml!\/reports\.zip!\/q3\/summary\.csv =====\nregion,total\nNorth,10/);
  assert.doesNotMatch(part.text, /MACOSX|DS_Store/);
  assert.deepEqual(part.meta.entries.map((entry) => entry.path), ['mail/update.eml', 'readme.txt']);
  const deep = await parseBytes(bytes, 'bundle.zip', { path: 'mail/update.eml!/reports.zip!/q3/summary.csv' });
  assert.equal(deep.text, 'region,total\nNorth,10');
});

test('zip: previews are cut with a line that says how to read all of it', async () => {
  const long = Array.from({ length: 2000 }, (_, index) => `Line ${index} of the long file.`).join('\n');
  const part = await parseBytes(zip({ 'long.txt': long }), 'a.zip');
  assert.match(part.text, /\[Only the first 8,000 characters are shown\. To read all of it, pass the path "long\.txt"\.\]/);
  assert.ok(part.text.length < 9000);
  const full = await parseBytes(zip({ 'long.txt': long }), 'a.zip', { path: 'long.txt' });
  assert.equal(full.text, long);
});

test('zip: only the first files are opened, and the rest is noted', async () => {
  const files = {};
  for (let index = 0; index < 25; index += 1) files[`f${String(index).padStart(2, '0')}.txt`] = `file ${index}`;
  const part = await parseBytes(zip(files), 'many.zip');
  assert.equal((part.text.match(/^===== /gm) ?? []).length, LIMITS.maxEntriesParsed);
  assert.equal(part.meta.entries.filter((entry) => entry.read).length, LIMITS.maxEntriesParsed);
  assert.ok(part.notes.some((note) => note.includes('Only the first 20 files are shown')));
});

test('zip: when time runs short the overview stops early with a note', async () => {
  const startedAt = Date.now() - (LIMITS.timeoutMs - 10_000);
  const part = await parseBytes(zip({ 'a.txt': 'a', 'b.txt': 'b' }), 'a.zip', { startedAt });
  assert.match(part.text, /1\. a\.txt/);
  assert.doesNotMatch(part.text, /=====/);
  assert.ok(part.notes.some((note) => note.includes('time limit')));
});

test('7z: list, preview and path', async () => {
  const bytes = await sevenZipCreate({ 'docs/a.txt': 'Alpha text', 'docs/b.csv': 'x,y\n1,2', 'docs/report.docx': buildDocx() });
  const part = await parseBytes(bytes, 'pack.7z');
  assert.equal(part.kind, '7z');
  assert.match(part.text, /1\. docs\/a\.txt \(10 bytes\)/);
  assert.match(part.text, /===== docs\/report\.docx =====\n# Quarterly Report/);
  assert.equal((await parseBytes(bytes, 'pack.7z', { path: 'docs/b.csv' })).text, 'x,y\n1,2');
  await assert.rejects(parseBytes(bytes, 'pack.7z', { path: 'docs/c.csv' }), { code: 'not_found' });
  assert.equal(process.exitCode, undefined, 'the WebAssembly runtime leaves the exit code alone');
});

test('passwords: 7z, 7z with encrypted names, zip', async () => {
  const plain = await sevenZipCreate({ 'secret.txt': 'Hidden plan' }, { password: 'pw123' });
  const names = await sevenZipCreate({ 'secret.txt': 'Hidden plan' }, { password: 'pw123', headerEncryption: true });
  const zipped = await sevenZipCreate({ 'secret.txt': 'Zip secret' }, { type: 'zip', password: 'pw123' });
  for (const [bytes, name, content] of [[plain, 'a.7z', 'Hidden plan'], [names, 'b.7z', 'Hidden plan'], [zipped, 'c.zip', 'Zip secret']]) {
    await assert.rejects(parseBytes(bytes, name), (error) => error.code === 'encrypted' && /password option/.test(error.message), name);
    await assert.rejects(parseBytes(bytes, name, { options: { password: 'wrong' } }), { code: 'wrong_password' }, name);
    const part = await parseBytes(bytes, name, { options: { password: 'pw123' } });
    assert.match(part.text, new RegExp(`===== secret\\.txt =====\\n${content}`), name);
    assert.equal((await parseBytes(bytes, name, { options: { password: 'pw123' }, path: 'secret.txt' })).text, content);
  }
});

test('tar, tar.gz as one container, single gz file', async () => {
  const tar = buildTar({ 'dir/one.txt': 'first file', 'two.md': '# Two' });
  const plain = await parseBytes(tar, 'files.tar');
  assert.equal(plain.kind, 'tar');
  assert.match(plain.text, /1\. dir\/one\.txt \(10 bytes\)\n2\. two\.md \(5 bytes\)/);
  const gz = await parseBytes(zlib.gzipSync(tar), 'files.tar.gz');
  assert.equal(gz.kind, 'tar.gz');
  assert.match(gz.text, /^TAR\.GZ archive "files\.tar\.gz" with files \(2\):\n1\. dir\/one\.txt/);
  assert.equal((await parseBytes(zlib.gzipSync(tar), 'files.tgz', { path: 'dir/one.txt' })).text, 'first file');
  const single = await parseBytes(zlib.gzipSync('just,a,csv\n'), 'data.csv.gz');
  assert.match(single.text, /1\. data\.csv \(11 bytes\)[\s\S]*===== data\.csv =====\njust,a,csv/);
  const made = await sevenZipCreate({ 'x.txt': 'from a 7-Zip tar' }, { type: 'tar' });
  assert.match((await parseBytes(made, 'made.tar')).text, /===== x\.txt =====\nfrom a 7-Zip tar/);
});

test('rar: stored archive', async () => {
  const part = await parseBytes(buildRar({ 'notes.txt': 'Stored in a rar', 'b.txt': 'second' }), 'old.rar');
  assert.equal(part.kind, 'rar');
  assert.match(part.text, /===== notes\.txt =====\nStored in a rar/);
  assert.equal((await parseBytes(buildRar({ 'notes.txt': 'Stored in a rar' }), 'old.rar', { path: 'notes.txt' })).text, 'Stored in a rar');
});

test('zip: same name twice, both reachable', async () => {
  const bytes = handZip([{ name: 'dup.txt', data: 'one' }, { name: 'dup.txt', data: 'two' }, { name: 'Dup.txt', data: 'three' }]);
  const part = await parseBytes(bytes, 'dups.zip');
  assert.deepEqual(part.meta.entries.map((entry) => entry.path), ['dup.txt', 'dup (2).txt', 'Dup (3).txt']);
  assert.equal((await parseBytes(bytes, 'dups.zip', { path: 'dup (2).txt' })).text, 'two');
  assert.equal((await parseBytes(bytes, 'dups.zip', { path: 'Dup (3).txt' })).text, 'three');
});
