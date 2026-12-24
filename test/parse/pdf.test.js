import assert from 'node:assert/strict';
import { test } from 'node:test';
import { parseAttachment } from '../../src/parse/dispatch.js';
import { LIMITS } from '../../src/parse/limits.js';
import * as fixtures from '../support/pdf-fixtures.js';

const read = (bytes, options = {}, limits = {}) =>
  parseAttachment({ bytes, filename: 'sample.pdf', contentType: 'application/pdf', options, limits: { ...LIMITS, ...limits } });

const rejects = (promise, code) => assert.rejects(promise, (error) => error.name === 'ParseError' && error.code === code);

/** Checks the invoice table: rows in order, cells aligned, the empty Qty cell visible. */
function assertInvoiceTable(text) {
  const lines = text.split('\n');
  const header = lines.find((line) => /^Item\s+Qty\s+Unit price\s+Total$/.test(line));
  assert.ok(header, `no table header in:\n${text}`);
  const row = (start) => lines.find((line) => line.startsWith(start));
  assert.match(row('Paper clips'), /^Paper clips\s+12\s+0\.50\s+6\.00$/);
  assert.match(row('Notebook A5'), /^Notebook A5\s+3\s+2\.10\s+6\.30$/);
  const stapler = row('Stapler');
  assert.match(stapler, /^Stapler\s+8\.25\s+8\.25$/);
  assert.equal(stapler.indexOf('8.25'), header.indexOf('Unit price'), 'price sits under its heading');
  assert.equal(row('Paper clips').indexOf('12'), header.indexOf('Qty'));
  assert.equal(stapler.lastIndexOf('8.25'), header.indexOf('Total'));
}

test('text PDF: page header, prose and an aligned table with an empty cell', async () => {
  const result = await read(fixtures.tablePdf());
  assert.equal(result.kind, 'pdf');
  assert.match(result.text, /^--- Page 1 of 1 ---\nExample Corp - Invoice 1042\nBilled to alice@example\.com for office supplies in March\./);
  assertInvoiceTable(result.text);
  assert.doesNotMatch(result.text, / {16,}|\n\n\n/, 'output stays compact');
  assert.deepEqual(result.meta, { pages: 1, pagesRead: 1, ocrPages: 0 });
  assert.equal(result.images.length, 0);
});

test('letter-spaced text comes out as normal words', async () => {
  const { text } = await read(fixtures.letterSpacedPdf());
  assert.match(text, /^Week of March 3$/m);
  assert.match(text, /^Team Schedule$/m);
  assert.match(text, /^Regular words follow on this line\.$/m);
});

test('two-column page is read one column at a time', async () => {
  const { text } = await read(fixtures.twoColumnPdf());
  const { LEFT, RIGHT } = fixtures.TWO_COLUMNS;
  assert.ok(text.includes(LEFT.join('\n')), text);
  assert.ok(text.includes(RIGHT.join('\n')), text);
  assert.ok(text.indexOf(LEFT[3]) < text.indexOf(RIGHT[0]));
});

test('rotated pages read correctly', async () => {
  const { text } = await read(fixtures.rotatedPdf());
  assert.match(text, /--- Page 1 of 2 ---\nRotated page heading\nSecond line of the rotated page\n--- Page 2 of 2 ---\nUpside down text line/);
});

test('filled form fields are listed after the page text', async () => {
  const { text } = await read(fixtures.formPdf());
  assert.match(text, /Subscribe:\n\nForm fields on this page:\n {2}full_name: Alice Example\n {2}email: alice@example\.com\n {2}subscribe: checked$/);
  assert.doesNotMatch(text, /notes:/);
});

test('mixed document: scanned page goes through OCR and keeps the table', async () => {
  const result = await read(await fixtures.mixedPdf());
  assert.deepEqual(result.meta, { pages: 3, pagesRead: 3, ocrPages: 1 });
  const [, first, second, third] = result.text.split(/--- Page \d of 3 ---\n/);
  assert.match(first, /Cover letter from Example Corp\./);
  assert.match(second, /Example Corp - Invoice 1042/);
  assert.match(second, /Payment is due within 30 days\./);
  assertInvoiceTable(second);
  assert.match(third, /Closing page with typed text\./);
  assert.equal(result.images.length, 1, 'a picture of the scan to check the OCR');
  assert.equal(result.images[0].label, 'scanned page 2');

  const textOnly = await read(await fixtures.mixedPdf(), { view: 'text' });
  assert.equal(textOnly.images.length, 0);
});

test('a garbage text layer is replaced by OCR', async () => {
  const result = await read(await fixtures.garbageLayerPdf());
  assert.equal(result.meta.ocrPages, 1);
  assert.match(result.text, /Invoice 1042/);
});

test('OCR stops at maxOcrPages and says what to ask next', async () => {
  const result = await read(await fixtures.scannedPdf(3), { view: 'text' }, { maxOcrPages: 1 });
  assert.equal(result.meta.ocrPages, 1);
  assert.equal(result.meta.pagesRead, 1);
  assert.match(result.text, /--- Page 2 of 3 ---\n\(This page is a scan and was not read; see the notes\.\)/);
  assert.deepEqual(result.notes, [
    'Pages 2-3 are scanned and were not read (at most 1 scanned page is read per request). Ask again with pages "2" to continue.',
  ]);
});

test('OCR stops when its time budget is used up', async () => {
  const result = await read(await fixtures.scannedPdf(2), { view: 'text' }, { ocrBudgetMs: -1 });
  assert.equal(result.meta.ocrPages, 0);
  assert.match(result.notes[0], /^Pages 1-2 are scanned and were not read because reading scans takes a long time\. Ask again with pages "1" to continue\.$/);
});

test('page ranges limit what is read', async () => {
  const pdf = fixtures.longPdf(30);
  const result = await read(pdf, { pages: '3-4, 28-40' });
  const headers = result.text.match(/--- Page \d+ of 30 ---/g);
  assert.deepEqual(headers, [3, 4, 28, 29, 30].map((page) => `--- Page ${page} of 30 ---`));
  assert.match(result.text, /This is page number 28\./);
  assert.equal(result.meta.pagesRead, 5);

  await assert.rejects(read(pdf, { pages: 'first' }), (error) => error.code === 'bad_request' && /"1-5,8"/.test(error.message));
  await assert.rejects(read(pdf, { pages: '5-2' }), (error) => error.code === 'bad_request');
  await assert.rejects(read(pdf, { pages: '31-40' }), (error) => error.code === 'bad_request' && /30 pages/.test(error.message));
});

test('pages beyond the text limit are named with the range to ask for', async () => {
  const result = await read(fixtures.longPdf(40), {}, { maxPdfTextPages: 10 });
  assert.equal(result.meta.pagesRead, 10);
  assert.deepEqual(result.notes, [
    'Pages 11-40 were not read (at most 10 pages are read per request). Ask again with pages "11-20" to continue.',
  ]);
});

test('page_images renders the requested pages up to the limit', async () => {
  const result = await read(fixtures.longPdf(6), { view: 'page_images' });
  assert.equal(result.images.length, LIMITS.maxPageImages);
  assert.deepEqual(result.images.map((image) => image.label), ['page 1', 'page 2', 'page 3', 'page 4']);
  for (const image of result.images) assert.ok(image.data.length <= LIMITS.maxImageBytes);
  assert.match(result.text, /This is page number 6\./);
  assert.match(result.notes[0], /Ask again with pages "5-6" and view "page_images"/);
});

test('passwords: missing, wrong and right', async () => {
  const pdf = await fixtures.encryptedPdf('example-secret');
  await assert.rejects(read(pdf), (error) => error.code === 'encrypted' && /password/.test(error.message));
  await rejects(read(pdf, { password: 'not-it' }), 'wrong_password');
  const opened = await read(pdf, { password: 'example-secret' });
  assertInvoiceTable(opened.text);
});

test('damaged and truncated files are reported as damaged', async () => {
  await rejects(read(fixtures.damagedPdf()), 'corrupt');
  await rejects(read(fixtures.truncatedPdf()), 'corrupt');
  await rejects(read(Buffer.from('%PDF-1.4\n')), 'corrupt');
});

test('an absurd page size is read and rendered within the limits', async () => {
  const result = await read(fixtures.hugePagePdf(), { view: 'page_images' });
  assert.match(result.text, /Tiny text on a giant page/);
  assert.equal(result.images.length, 1);
});

test('a page with very many characters falls back to plain text', async () => {
  const { text, meta } = await read(fixtures.crowdedPdf());
  assert.equal(meta.ocrPages, 0);
  assert.match(text, /Row 1099 abcdefghij/);
});
