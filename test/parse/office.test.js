import { test } from 'node:test';
import assert from 'node:assert/strict';
import { LIMITS } from '../../src/parse/limits.js';
import { ParseError } from '../../src/parse/errors.js';
import { buildDocx, buildPptx, buildSheet, buildOds, buildOdt, buildOdp, buildWorkbook, parseBytes, zip, makePng } from '../support/office-build.js';
import * as XLSX from 'xlsx';

test('docx: headings, lists, tables, notes, comments, text box, header, footer, chart, picture', async () => {
  const part = await parseBytes(buildDocx(), 'report.docx');
  assert.equal(part.kind, 'docx');
  const text = part.text;
  assert.match(text, /^# Quarterly Report/);
  assert.match(text, /\n# Overview\n/);
  assert.match(text, /\n## Regions\n/);
  assert.match(text, /- North\n- South\n {2}- Coastal towns/);
  assert.match(text, /1\. First step\n2\. Second step/);
  assert.match(text, /\| Region \| Q1 \| Q2 \|\n\| --- \| --- \| --- \|\n\| North \| 1,200 \| 1,350 \|/);
  assert.match(text, /\| Total \\\| all \| {2}\| 2,550 \|/, 'merged cell padded, pipe escaped');
  assert.match(text, /Revenue rose 12%\./, 'field result kept, field code dropped');
  assert.doesNotMatch(text, /MERGEFIELD|Deleted words/);
  assert.match(text, /Inserted words/);
  assert.match(text, /grew in every region\[\^1\]/);
  assert.match(text, /\[\^1\]: Figures are unaudited\./);
  assert.match(text, /\[comment 1\] Alice Example: Please check this number\./);
  assert.match(text, /\[Text box\]\nCallout: shipping resumes Monday/);
  assert.equal(text.match(/Callout: shipping resumes Monday/g).length, 1, 'fallback copy of the text box is skipped');
  assert.match(text, /Header: Example Corp - Internal/);
  assert.match(text, /Footer: Page 1/);
  assert.match(text, /Chart 1: Quarterly revenue \(column chart; axes: Quarter\)\n\| Quarter \| 2025 \| 2026 \|/);
  assert.match(text, /\| Q2 \| \$1,350\.50 \| \$1,600\.00 \|/);
  assert.match(text, /\[Picture 1: Sales floor photo\]/);
  assert.deepEqual(part.images.map((image) => image.label), ['Picture 1']);
  assert.doesNotMatch(text, /\n{3,}/);
});

test('docx: view text sends no pictures', async () => {
  const part = await parseBytes(buildDocx(), 'report.docx', { options: { view: 'text' } });
  assert.equal(part.images.length, 0);
});

test('pptx: slide order from the presentation, title first, chart values, SmartArt, notes, hidden', async () => {
  const part = await parseBytes(buildPptx(), 'deck.pptx');
  const text = part.text;
  const order = ['## Slide 1: Agenda', '## Slide 2: Results 2026', '## Slide 3: Store table', '## Slide 4 (hidden): Backup slide'].map((heading) =>
    text.indexOf(heading)
  );
  assert.ok(order.every((at, index) => at >= 0 && (index === 0 || at > order[index - 1])), text);
  assert.match(text, /## Slide 1: Agenda\n\n- Welcome\n- Numbers\n- Next steps/);
  assert.match(text, /- Revenue grew in every store\n {2}- Downtown led the growth/);
  assert.ok(text.indexOf('Side note in a text box') < text.indexOf('Revenue grew'), 'shapes in reading order');
  assert.match(text, /Chart 1: Revenue by quarter \(column chart; axes: Quarter\)\n\| Quarter \| 2025 \| 2026 \|\n\| --- \| --- \| --- \|\n\| Q1 \| \$1,200\.00 \| \$1,450\.00 \|/);
  assert.match(text, /Notes: Mention the new store opening\./);
  assert.match(text, /\| Store \| Visits \|\n\| --- \| --- \|\n\| Downtown \| 1,024 \|/);
  assert.match(text, /- Plan\n- Build\n {2}- Test the build/);
  assert.deepEqual(part.meta.hiddenSlides, [4]);
  assert.deepEqual(part.images.map((image) => image.label), ['Slide 1: Store front']);
  assert.ok(part.notes.some((note) => note.includes('hidden')));
});

test('pptx: pages selects slides', async () => {
  const part = await parseBytes(buildPptx(), 'deck.pptx', { options: { pages: '2-3' } });
  assert.doesNotMatch(part.text, /Slide 1:/);
  assert.match(part.text, /## Slide 2: Results 2026/);
  assert.match(part.text, /## Slide 3: Store table/);
  assert.doesNotMatch(part.text, /Slide 4/);
  assert.deepEqual(part.meta.shownSlides, [2, 3]);
  await assert.rejects(parseBytes(buildPptx(), 'deck.pptx', { options: { pages: 'two' } }), { code: 'bad_request' });
  await assert.rejects(parseBytes(buildPptx(), 'deck.pptx', { options: { pages: '9-12' } }), { code: 'bad_request' });
});

for (const bookType of ['xlsx', 'xlsb', 'xls']) {
  test(`sheet (${bookType}): displayed values, results instead of formulas, hidden sheets, trimmed edges`, async () => {
    const part = await parseBytes(buildSheet(bookType), `book.${bookType}`);
    assert.equal(part.kind, 'sheet');
    const text = part.text;
    assert.match(text, /### Sheet: Sales\nItem,Date,Share,Price,Total\n/);
    assert.match(text, /Widget,2026-01-01,12\.5%,\$19\.50,39/);
    assert.match(text, /Gadget,2026-01-02,50\.0%,"\$1,234\.50","2,469"/);
    assert.doesNotMatch(text, /D2\*2/);
    assert.match(text, /### Sheet: Lookup \(hidden\)\nsecret,value/);
    assert.match(text, /### Sheet: Offset\nOffset cell(\n|$)/, 'empty rows and columns around the data are trimmed');
  });
}

test('sheet (ods): shown text, hidden table, a million empty rows trimmed', async () => {
  const part = await parseBytes(buildOds(), 'book.ods');
  assert.equal(part.kind, 'sheet');
  assert.equal(part.text, '### Sheet: Sales\nItem,Date,Share,Price,Total\nWidget,2026-01-01,12.5%,$19.50,39\n\n### Sheet: Lookup (hidden)\nsecret,value');
});

test('sheet: the cell limit is respected with a note', async () => {
  const rows = [];
  for (let row = 0; row < 300; row += 1) rows.push([`r${row}`, row, row * 2]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), 'Big');
  const bytes = Buffer.from(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }));
  const part = await parseBytes(bytes, 'big.xlsx', { limits: { ...LIMITS, maxSheetCells: 150 } });
  const lines = part.text.split('\n').filter((line) => /^r\d+,/.test(line));
  assert.ok(lines.length >= 40 && lines.length <= 60, `kept ${lines.length} rows`);
  assert.ok(part.notes.some((note) => note.includes('150')));
});

test('sheet: pictures and charts inside an xlsx', async () => {
  const base = buildSheet('xlsx');
  const { unzipSync } = await import('fflate');
  const files = Object.fromEntries(Object.entries(unzipSync(base)).map(([name, data]) => [name, Buffer.from(data)]));
  files['xl/media/image1.png'] = makePng(150, 150, 4);
  files['xl/media/logo.png'] = makePng(20, 20, 2);
  const { chartXml } = await import('../support/office-build.js');
  files['xl/charts/chart1.xml'] = chartXml({ title: 'Share by item', type: 'pieChart' });
  const part = await parseBytes(zip(files), 'book.xlsx');
  assert.match(part.text, /Chart 1: Share by item \(pie chart; axes: Quarter\)/);
  assert.equal(part.images.length, 1, 'the tiny logo is skipped');
});

test('odt: headings, footnotes, lists, tables with repeated empty cells', async () => {
  const part = await parseBytes(buildOdt(), 'notes.odt');
  assert.equal(part.kind, 'odt');
  assert.match(part.text, /^# Meeting notes\n\nAttendees agreed\[\^1\] on the plan\. {2}Done\./);
  assert.match(part.text, /- Book the venue\n- Send invites\n {2}- Partners first/);
  assert.match(part.text, /\| Task \| Owner \|\n\| --- \| --- \|\n\| Venue \| alice@example\.com \|/);
  assert.match(part.text, /\[\^1\]: By a show of hands\./);
  assert.equal(part.images.length, 1, 'stored picture sent, remote link not followed');
});

test('odp: slides with title first and notes', async () => {
  const part = await parseBytes(buildOdp(), 'slides.odp');
  assert.equal(part.kind, 'odp');
  assert.match(part.text, /^## Slide 1: Kickoff\n\n- First point\n\nNotes: Speak slowly\.\n\n## Slide 2: Wrap-up$/);
});

test('ods written with the mimetype entry out of place is still read as a spreadsheet', async () => {
  const workbook = buildWorkbook();
  const bytes = Buffer.from(XLSX.write(workbook, { type: 'buffer', bookType: 'ods' }));
  const part = await parseBytes(bytes, 'book.ods');
  assert.equal(part.kind, 'sheet');
});

test('a docx without its main part is reported as damaged', async () => {
  const bytes = zip({ '[Content_Types].xml': '<Types/>', 'word/document.xml': '<w:document xmlns:w="x"><w:body>' });
  await assert.rejects(parseBytes(bytes, 'x.docx'), (error) => error instanceof ParseError && error.code === 'corrupt');
});
