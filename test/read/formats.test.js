import { test } from 'node:test';
import assert from 'node:assert/strict';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import zlib from 'node:zlib';
import sharp from 'sharp';
import { createReader } from '../../src/read/index.js';
import { buildDocx, buildOdp, buildOds, buildOdt, buildPptx, buildSheet, zip } from '../support/office-build.js';
import { buildDoc, buildMsg, buildPpt } from '../support/ole-build.js';
import { buildEml } from '../support/mail-build.js';
import { buildRar, buildTar, sevenZipCreate } from '../support/archive-build.js';
import { encryptedPdf, scannedPdf, tablePdf } from '../support/pdf-fixtures.js';
import { bmpPicture, heicPicture, photoWithExif } from '../support/image-fixtures.js';
import { seconds } from '../support/seconds.js';

// The other reader tests call the readers directly. These run one file of every kind
// the way the extension does it, in a thread of its own.

// In a test of the packed extension its own reader is used.
const packed = process.env.OUTLOOK_ATTACHMENTS_PROGRAM;
const read = createReader(packed ? { workerFile: pathToFileURL(join(dirname(packed), 'worker.js')) } : {});
const words = { 'notes/a.txt': 'Alpha text', 'notes/@list.txt': 'A name with an at sign' };

const CASES = [
  ['report.docx', () => buildDocx(), 'docx', /Example Corp/],
  ['deck.pptx', () => buildPptx(), 'pptx', /## Slide 1/],
  ['book.xlsx', () => buildSheet('xlsx'), 'sheet', /### Sheet: /],
  ['book.xlsb', () => buildSheet('xlsb'), 'sheet', /### Sheet: /],
  ['book.xls', () => buildSheet('biff8'), 'sheet', /### Sheet: /],
  ['book.ods', () => buildOds(), 'sheet', /### Sheet: /],
  ['letter.odt', () => buildOdt(), 'odt', /\w{4}/],
  ['show.odp', () => buildOdp(), 'odp', /## Slide 1/],
  ['memo.doc', () => buildDoc(), 'doc', /Example Corp Memo/],
  ['old.ppt', () => buildPpt(), 'ppt', /Quarterly review/],
  ['note.rtf', () => Buffer.from('{\\rtf1\\ansi Hello from {\\b RTF}.\\par}'), 'rtf', /Hello from .*RTF/],
  ['page.html', () => Buffer.from('<h1>Title</h1><p style="display:none">secret</p><p>Body</p>'), 'html', /^# Title\s+Body$/],
  ['note.txt', () => Buffer.from('plain words'), 'text', /^plain words$/],
  ['mail.eml', () => buildEml({ text: 'See the list.', attachments: [{ name: 'list.csv', type: 'text/csv', data: Buffer.from('a,b\n1,2') }] }), 'eml', /See the list\.[\s\S]*list\.csv[\s\S]*a,b\n1,2/],
  ['mail.msg', () => buildMsg({ subject: 'Hello', body: 'Text of the message', attachments: [] }), 'msg', /Subject: Hello[\s\S]*Text of the message/],
  ['files.zip', () => zip(words), 'zip', /Alpha text[\s\S]*at sign/],
  ['files.7z', () => sevenZipCreate(words), '7z', /Alpha text[\s\S]*at sign|at sign[\s\S]*Alpha text/],
  ['files.rar', () => buildRar(words), 'rar', /Alpha text/],
  ['files.tar', () => buildTar(words), 'tar', /Alpha text/],
  ['files.tar.gz', () => zlib.gzipSync(buildTar(words)), 'tar.gz', /Alpha text/],
  ['data.csv.gz', () => zlib.gzipSync('a,b\n1,2'), 'gzip', /a,b\n1,2/],
  ['invoice.pdf', () => tablePdf(), 'pdf', /^Stapler\s+8\.25\s+8\.25$/m],
  ['scan.pdf', () => scannedPdf(), 'pdf', /^Stapler\s+8\.25\s+8\.25$/m],
  ['photo.jpg', () => photoWithExif(), 'image', /./],
  ['photo.webp', async () => sharp(await photoWithExif()).webp().toBuffer(), 'image', /./],
  ['photo.tiff', async () => sharp(await photoWithExif()).tiff().toBuffer(), 'image', /./],
  ['photo.heic', () => heicPicture(), 'image', /./],
  ['photo.bmp', () => bmpPicture(), 'image', /./],
  ['photo.avif', async () => sharp(await photoWithExif()).avif({ effort: 0 }).toBuffer(), 'image', /./],
];

for (const [filename, build, kind, expected] of CASES) {
  test(`in its own thread: ${filename}`, async () => {
    const result = await read({ bytes: await build(), filename });
    assert.equal(result.kind, kind);
    assert.match(result.text, expected);
    assert.doesNotMatch(result.text, /Could not be read/);
    assert.deepEqual(result.faults, []);
    if (kind === 'image') assert.equal(result.images.length, 1);
  });
}

test('in its own thread: a file inside an archive by path, also with an odd name', async () => {
  for (const [filename, bytes] of [
    ['a.zip', zip(words)],
    ['a.7z', await sevenZipCreate(words)],
    ['a.tar.gz', zlib.gzipSync(buildTar(words))],
  ]) {
    const result = await read({ bytes, filename, options: { path: 'notes/@list.txt' } });
    assert.equal(result.text, 'A name with an at sign', filename);
  }
});

test('in its own thread: passwords for 7z, ZIP and PDF', async () => {
  for (const [filename, bytes] of [
    ['secret.7z', await sevenZipCreate(words, { password: 'open sesame' })],
    ['secret.zip', await sevenZipCreate(words, { type: 'zip', password: 'open sesame' })],
    ['secret.pdf', await encryptedPdf('open sesame')],
  ]) {
    const job = { bytes, filename };
    await assert.rejects(read(job), { code: 'encrypted' }, filename);
    await assert.rejects(read({ ...job, options: { password: 'wrong' } }), { code: 'wrong_password' }, filename);
    const opened = await read({ ...job, options: { password: 'open sesame' } });
    assert.ok(opened.text.length > 10, filename);
  }
});

test('in its own thread: an archive with very many files still gives its list', async () => {
  const files = Object.fromEntries(Array.from({ length: 900 }, (_, index) => [`a folder with a long name/report number ${index}.txt`, `report ${index}`]));
  const result = await read({ bytes: zip(files), filename: 'many.zip' });
  assert.match(result.text, /report number 899\.txt/);
});

test('in its own thread: text that makes careless patterns run forever is read at once', async () => {
  const many = 1_000_000;
  const jobs = {
    'spaces.txt': ' '.repeat(many) + 'x',
    'open-tags.html': '<a '.repeat(many),
    'style.html': `<style>${'a '.repeat(many)}</style><p>x</p>`,
    'comments.html': `<style>${'/*'.repeat(many)}</style><p>x</p>`,
    'cell.html': `<table><tr><td>a</td><td>${' '.repeat(many)}x</td></tr><tr><td>a</td><td>b</td></tr></table>`,
    'spaces.rtf': `{\\rtf1 ${' '.repeat(many)}x}`,
  };
  for (const [filename, content] of Object.entries(jobs)) {
    const startedAt = Date.now();
    await read({ bytes: Buffer.from(content), filename });
    assert.ok(Date.now() - startedAt < seconds(10), `${filename} took ${Date.now() - startedAt} ms`);
  }
});
