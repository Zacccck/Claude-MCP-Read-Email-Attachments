import { test } from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';
import CFB from 'cfb';
import * as XLSX from 'xlsx';
import { LIMITS } from '../../src/parse/limits.js';
import { ParseError } from '../../src/parse/errors.js';
import { buildStoredZip } from '../../src/parse/zip.js';
import { parseBytes, zip, contentTypes, rels, buildDocx, buildPptx, buildSheet, buildOdt, buildOds, buildOdp, NS } from '../support/office-build.js';
import { buildDoc, buildPpt, buildMsg } from '../support/ole-build.js';
import { buildEml, buildNestedEml } from '../support/mail-build.js';
import { handZip, zipBomb, sevenZipCreate, buildRar, buildTar } from '../support/archive-build.js';
import { seconds } from '../support/seconds.js';

const SMALL = { ...LIMITS, maxEntryBytes: 4 * 1024 * 1024, maxExpandedBytes: 12 * 1024 * 1024 };
const USER_MESSAGE = /^[A-Z][^/\\\n]{5,160}[.)]$/;

/** Either a short ParseError with a plain message, or a result. Never anything else, and never slow. */
async function settle(promise, maxMs = seconds(15)) {
  const started = Date.now();
  try {
    const part = await promise;
    assert.ok(Date.now() - started < maxMs, `took ${Date.now() - started} ms`);
    return { part };
  } catch (error) {
    assert.ok(error instanceof ParseError, `not a ParseError: ${error?.stack ?? error}`);
    assert.match(error.message, USER_MESSAGE);
    assert.ok(Date.now() - started < maxMs, `took ${Date.now() - started} ms`);
    return { error };
  }
}

test('zip bomb: one entry of 200 MB zeros stops at the entry limit', async () => {
  const bomb = zipBomb(200 * 1024 * 1024);
  assert.ok(bomb.length < 300_000);
  const overview = await parseBytes(bomb, 'bomb.zip');
  assert.match(overview.text, /zeros\.bin \(200\.0 MB\)[\s\S]*\(Could not be read: A file inside is too large to be opened\.\)/);
  await assert.rejects(parseBytes(bomb, 'bomb.zip', { path: 'zeros.bin' }), { code: 'too_large' });
});

test('zip bomb: many bombs share one budget for the whole job', async () => {
  const inner = zipBomb(8 * 1024 * 1024);
  const files = Array.from({ length: 20 }, (_, index) => ({ name: `copy${index}.zip`, data: inner, method: 0 }));
  const { part, error } = await settle(parseBytes(handZip(files), 'many.zip', { limits: SMALL }));
  if (error) assert.equal(error.code, 'too_large');
  else assert.ok(part.notes.some((note) => /limit|budget|too much/i.test(note)) || /too large/.test(part.text), part.notes.join('|'));
});

test('zip in zip in zip: depth is limited, and a path past the limit is refused', async () => {
  const nested = zip({ 'l1.zip': zip({ 'l2.zip': zip({ 'l3.zip': zip({ 'l4.zip': zip({ 'deep.txt': 'deep' }) }) }) }) });
  const part = await parseBytes(nested, 'nested.zip');
  assert.match(part.text, /===== l1\.zip!\/l2\.zip!\/l3\.zip =====/);
  assert.match(part.text, /\(Could not be read: This file sits too many levels deep to be opened\.\)/);
  await assert.rejects(parseBytes(nested, 'nested.zip', { path: 'l1.zip!/l2.zip!/l3.zip!/l4.zip!/deep.txt' }), { code: 'unsupported' });
});

test('zip with lying sizes: the real size counts, not the declared one', async () => {
  const liar = handZip([{ name: 'small.txt', data: Buffer.alloc(6 * 1024 * 1024, 0x41), declaredSize: 10 }]);
  const { part, error } = await settle(parseBytes(liar, 'liar.zip', { limits: SMALL, path: 'small.txt' }));
  assert.equal(part, undefined);
  assert.equal(error.code, 'too_large');
});

test('zip with overlapping entries is refused', async () => {
  const bytes = handZip([{ name: 'a.txt', data: 'hello' }, { name: 'b.txt', data: 'world' }], { duplicateCentral: 3 });
  await assert.rejects(parseBytes(bytes, 'overlap.zip'), { code: 'corrupt' });
});

test('zip with 100,000 entries lists the first ones and stays quick', async () => {
  const files = Array.from({ length: 100_000 }, (_, index) => ({ name: `f/${index}.txt`, data: Buffer.alloc(0) }));
  const { part } = await settle(parseBytes(buildStoredZip(files), 'many.zip'), 10_000);
  assert.match(part.text, /with files \(100,000\)/);
  assert.equal(part.meta.entries.length, LIMITS.maxEntriesListed);
  assert.ok(part.notes.some((note) => note.includes('Only the first 1,000 files are listed')));
});

test('names with ../, control characters, bidi overrides and the path separator are only labels', async () => {
  const bytes = handZip([
    { name: '../../etc/passwd', data: 'x' },
    { name: 'evil\u202Etxt.exe', data: 'y' },
    { name: 'a\u0007b\nc.txt', data: 'z' },
    { name: 'x!/y.txt', data: 'w' },
    { name: 'C:\\temp\\win.txt', data: 'v' },
  ]);
  const part = await parseBytes(bytes, 'names.zip');
  const listed = part.meta.entries.map((entry) => entry.path);
  assert.deepEqual(listed, ['../../etc/passwd', 'eviltxt.exe', 'abc.txt', 'x!_/y.txt', 'C:/temp/win.txt']);
  assert.doesNotMatch(part.text, /[\u0000-\u0008\u000b-\u001f\u202a-\u202e\u2066-\u2069]/);
  assert.equal((await parseBytes(bytes, 'names.zip', { path: '../../etc/passwd' })).text, 'x');
  assert.equal((await parseBytes(bytes, 'names.zip', { path: 'x!_/y.txt' })).text, 'w');
});

function docxWithBody(documentXml) {
  return zip({
    '[Content_Types].xml': contentTypes([['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml']]),
    '_rels/.rels': rels([['rId1', 'officeDocument', 'word/document.xml']]),
    'word/document.xml': documentXml,
  });
}

test('XML with entity expansion or an external entity is refused', async () => {
  const laughs = `<?xml version="1.0"?><!DOCTYPE w [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;"><!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;">]><w:document xmlns:w="${NS.w}"><w:body><w:p><w:r><w:t>&c;</w:t></w:r></w:p></w:body></w:document>`;
  const external = `<?xml version="1.0"?><!DOCTYPE w [<!ENTITY x SYSTEM "file:///etc/hosts">]><w:document xmlns:w="${NS.w}"><w:body><w:p><w:r><w:t>&x;</w:t></w:r></w:p></w:body></w:document>`;
  for (const xml of [laughs, external]) {
    const { error } = await settle(parseBytes(docxWithBody(xml), 'x.docx'));
    assert.equal(error.code, 'corrupt');
  }
});

test('deeply nested XML is refused without a stack overflow', async () => {
  const deep = `<w:document xmlns:w="${NS.w}"><w:body>${'<w:sdt><w:sdtContent>'.repeat(50_000)}<w:p/>${'</w:sdtContent></w:sdt>'.repeat(50_000)}</w:body></w:document>`;
  const { error } = await settle(parseBytes(docxWithBody(deep), 'deep.docx'));
  assert.equal(error.code, 'corrupt');
});

test('an xlsx that claims a million columns and rows prints only its filled cells', async () => {
  const sheet = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:XFD1048576"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Start</t></is></c></row><row r="1048576"><c r="XFD1048576"><v>42</v></c></row></sheetData></worksheet>`;
  const bytes = zip({
    '[Content_Types].xml': contentTypes([
      ['/xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
      ['/xl/worksheets/sheet1.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'],
    ]),
    '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS.r}"><sheets><sheet name="Huge" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
    'xl/worksheets/sheet1.xml': sheet,
  });
  const { part } = await settle(parseBytes(bytes, 'huge.xlsx'), seconds(5));
  assert.match(part.text, /### Sheet: Huge\n\(Cells listed by address, because they are spread far apart\.\)\nA1: Start\nXFD1048576: 42/);
  assert.ok(part.text.length < 200);
});

test('a spreadsheet with very many filled cells keeps to the cell limit', async () => {
  const rows = Array.from({ length: 2000 }, (_, row) => Array.from({ length: 50 }, (_, column) => row * 50 + column));
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), 'Numbers');
  const bytes = Buffer.from(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }));
  const { part } = await settle(parseBytes(bytes, 'big.xlsx', { limits: { ...LIMITS, maxSheetCells: 10_000 } }));
  const cells = part.text.split('\n').filter((line) => /^\d/.test(line)).length * 50;
  assert.ok(cells <= 10_000 + 50, `${cells} cells`);
  assert.ok(part.notes.length > 0);
});

const SAMPLES = {
  'report.docx': buildDocx,
  'deck.pptx': buildPptx,
  'book.xlsx': () => buildSheet('xlsx'),
  'book.xls': () => buildSheet('xls'),
  'book.xlsb': () => buildSheet('xlsb'),
  'notes.odt': buildOdt,
  'book.ods': buildOds,
  'slides.odp': buildOdp,
  'memo.doc': buildDoc,
  'old.ppt': buildPpt,
  'mail.msg': () => buildMsg({ subject: 'Hi', body: 'Body text', recipients: [], attachments: [{ name: 'a.txt', data: Buffer.from('attached text') }] }),
  'mail.eml': () => buildEml({ text: 'Body', attachments: [{ name: 'a.txt', type: 'text/plain', data: 'attached text' }] }),
  'files.zip': () => zip({ 'a.txt': 'some text here', 'b.txt': 'more text' }),
  'files.tar': () => buildTar({ 'a.txt': 'some text here' }),
  'files.tar.gz': () => zlib.gzipSync(buildTar({ 'a.txt': 'some text here' })),
  'old.rar': () => buildRar({ 'a.txt': 'some text here' }),
  'doc.rtf': () => Buffer.from('{\\rtf1\\ansi Hello {\\b world}\\par}'),
  'page.html': () => Buffer.from('<html><body><p>Hello</p><table><tr><td>a</td></tr></table></body></html>'),
};

test('damaged and truncated copies of every format end with a plain error or partial text', async () => {
  for (const [name, build] of Object.entries(SAMPLES)) {
    const bytes = build();
    const cuts = [Math.floor(bytes.length / 2), Math.floor(bytes.length * 0.9), 64, 600];
    for (const cut of cuts) await settle(parseBytes(bytes.subarray(0, Math.min(cut, bytes.length - 1)), name), 10_000);
    for (let seed = 1; seed <= 3; seed += 1) {
      const damaged = Buffer.from(bytes);
      for (let index = 0; index < 20; index += 1) {
        const at = (seed * 7919 * (index + 1)) % damaged.length;
        damaged[at] ^= 0x5a;
      }
      await settle(parseBytes(damaged, name), 10_000);
    }
  }
});

test('damaged 7z archives end with a plain error', async () => {
  const bytes = await sevenZipCreate({ 'a.txt': 'some text here, '.repeat(200), 'b.txt': 'more' });
  for (const cut of [40, Math.floor(bytes.length / 2), bytes.length - 3]) await settle(parseBytes(bytes.subarray(0, cut), 'a.7z'));
  const damaged = Buffer.from(bytes);
  damaged[40] ^= 0xff;
  damaged[damaged.length - 20] ^= 0xff;
  await settle(parseBytes(damaged, 'a.7z'));
});

test('a password-protected Office file says so', async () => {
  const container = CFB.utils.cfb_new();
  CFB.utils.cfb_add(container, 'EncryptionInfo', Buffer.alloc(200, 1));
  CFB.utils.cfb_add(container, 'EncryptedPackage', Buffer.alloc(4096, 2));
  CFB.utils.cfb_del(container, '\u0001Sh33tJ5');
  const bytes = Buffer.from(CFB.write(container, { type: 'buffer' }));
  await assert.rejects(parseBytes(bytes, 'secret.docx'), { code: 'encrypted' });
  await assert.rejects(parseBytes(bytes, 'secret.xlsx'), { code: 'encrypted' });
});

test('gz and 7z bombs stop at the entry limit', async () => {
  const gz = zlib.gzipSync(Buffer.alloc(30 * 1024 * 1024));
  const gzPart = await parseBytes(gz, 'zeros.gz', { limits: SMALL });
  assert.match(gzPart.text, /\(Could not be read: A file inside is too large to be opened\.\)/);
  const tgz = zlib.gzipSync(buildTar({ 'zeros.bin': Buffer.alloc(30 * 1024 * 1024) }));
  await settle(parseBytes(tgz, 'zeros.tgz', { limits: SMALL }));
  const sevenZip = await sevenZipCreate({ 'z1.bin': Buffer.alloc(20 * 1024 * 1024), 'z2.bin': Buffer.alloc(20 * 1024 * 1024) });
  assert.ok(sevenZip.length < 20_000);
  const part = await parseBytes(sevenZip, 'bomb.7z', { limits: SMALL });
  assert.equal((part.text.match(/too large to be opened/g) ?? []).length, 2);
  await assert.rejects(parseBytes(sevenZip, 'bomb.7z', { limits: SMALL, path: 'z1.bin' }), { code: 'too_large' });
});

test('emails nested ten deep: the overview stops at the depth limit, paths still work within it', async () => {
  const bytes = buildNestedEml(10);
  const { part } = await settle(parseBytes(bytes, 'deep.eml'));
  assert.match(part.text, /Subject: Level 9/);
  assert.match(part.text, /too many levels deep/);
  const inner = await parseBytes(bytes, 'deep.eml', { path: 'level-8.eml!/level-7.eml!/level-6.eml' });
  assert.match(inner.text, /Subject: Level 6/);
  await assert.rejects(parseBytes(bytes, 'deep.eml', { path: 'level-8.eml!/level-7.eml!/level-6.eml!/level-5.eml' }), { code: 'unsupported' });
});

test('an email whose MIME parts are nested thousands deep is handled', async () => {
  let body = 'Content-Type: text/plain\r\n\r\ninnermost';
  for (let level = 0; level < 3000; level += 1) {
    body = `Content-Type: multipart/mixed; boundary="b${level}"\r\n\r\n--b${level}\r\n${body}\r\n--b${level}--`;
  }
  await settle(parseBytes(Buffer.from(`From: a@example.com\r\nSubject: deep\r\n${body}`), 'deep-mime.eml'));
});

test('empty files of every type are reported as empty', async () => {
  for (const name of Object.keys(SAMPLES)) {
    const part = await parseBytes(Buffer.alloc(0), name);
    assert.equal(part.kind, 'empty', name);
  }
});

test('the content decides the format, not the extension', async () => {
  assert.equal((await parseBytes(buildPptx(), 'notes.txt')).kind, 'pptx');
  assert.equal((await parseBytes(buildDocx(), 'photo.jpg')).kind, 'docx');
  assert.equal((await parseBytes(zip({ 'a.txt': 'zipped' }), 'report.docx')).kind, 'zip');
  assert.equal((await parseBytes(buildDoc(), 'sheet.xls')).kind, 'doc');
  const text = await parseBytes(Buffer.from('plain words, nothing else'), 'archive.zip');
  assert.equal(text.text, 'plain words, nothing else');
});

test('RTF with very deep groups and huge hex runs stays quick', async () => {
  const deep = Buffer.from('{\\rtf1 ' + '{'.repeat(100_000) + 'deep' + '}'.repeat(100_000) + '}');
  await settle(parseBytes(deep, 'deep.rtf'), seconds(5));
  const hex = Buffer.from("{\\rtf1\\ansi " + "\\'41".repeat(500_000) + '}');
  const { part } = await settle(parseBytes(hex, 'hex.rtf'), seconds(5));
  assert.equal(part.text.length, 500_000);
});

test('HTML with deep nesting and huge tables stays quick', async () => {
  const deep = Buffer.from('<div>'.repeat(100_000) + 'deep text' + '</div>'.repeat(100_000));
  await settle(parseBytes(deep, 'deep.html'), seconds(5));
  const rows = '<tr><td>a</td><td>b</td></tr>'.repeat(50_000);
  const { part } = await settle(parseBytes(Buffer.from(`<table>${rows}</table>`), 'big.html'), seconds(5));
  assert.ok(part.text.length > 100_000);
});
