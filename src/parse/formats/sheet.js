import * as XLSX from 'xlsx';
import * as cptable from 'xlsx/dist/cpexcel.full.mjs';
import { ZipIndex, buildStoredZip } from '../zip.js';
import { parseXml } from '../xml.js';
import { chartToText } from '../charts.js';
import { compactText, formatCount } from '../text-util.js';
import { sendPictures } from '../media.js';
import { ParseError } from '../errors.js';

// Spreadsheets (.xlsx, .xlsm, .xlsb, .xls, .ods) through SheetJS. Zip-based files are
// unpacked by our own counting reader first and handed over as a checked copy, so a
// bomb never reaches the library.

XLSX.set_cptable(cptable);

const LEFT_OUT = /^(xl\/media\/|xl\/embeddings\/|xl\/printerSettings\/|docProps\/thumbnail|Pictures\/|Thumbnails\/|xl\/vbaProject\.bin$|xl\/activeX\/)/i;

export async function parse(input, ctx) {
  const isZip = input.bytes.readUInt32LE(0) === 0x04034b50 || input.bytes.readUInt32LE(0) === 0x06054b50;
  let data = input.bytes;
  let zip = null;
  let sheetRows = 0;
  let odfHidden = new Set();
  if (isZip) {
    zip = new ZipIndex(input.bytes, ctx);
    const manifest = zip.read('META-INF/manifest.xml');
    if (manifest && manifest.includes('encryption-data')) {
      throw new ParseError('encrypted', 'This spreadsheet is protected with a password and cannot be opened.');
    }
    const files = [];
    let cells = 0;
    let rows = 0;
    for (const entry of zip.entries) {
      if (LEFT_OUT.test(entry.name) || entry.encrypted) continue;
      const bytes = zip.read(entry.name);
      files.push({ name: entry.name, data: bytes });
      if (entry.name === 'content.xml') odfHidden = hiddenOdfTables(bytes);
      if (/^xl\/worksheets\/[^/]+\.xml$/i.test(entry.name) || entry.name === 'content.xml') {
        const counted = countCells(bytes);
        cells += counted.cells;
        rows += counted.rows;
      }
      ctx.checkTime();
    }
    if (cells > ctx.limits.maxSheetCells * 1.2 && rows > 0) {
      sheetRows = Math.max(100, Math.ceil((rows * ctx.limits.maxSheetCells) / cells) + 1);
    }
    // The library needs styles.xml in an OpenDocument file, though the format does not.
    if (zip.has('content.xml') && !zip.has('styles.xml')) {
      files.push({ name: 'styles.xml', data: Buffer.from('<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>') });
    }
    data = buildStoredZip(files);
  }

  let workbook;
  try {
    workbook = XLSX.read(data, {
      type: 'buffer',
      dense: true,
      cellFormula: false,
      cellHTML: false,
      cellStyles: false,
      cellText: true,
      cellDates: false,
      bookVBA: false,
      bookFiles: false,
      sheetStubs: false,
      ...(sheetRows ? { sheetRows } : {}),
    });
  } catch (error) {
    const message = String(error?.message ?? '');
    if (/password|encrypt/i.test(message)) {
      throw new ParseError('encrypted', 'This spreadsheet is protected with a password and cannot be opened.');
    }
    if (error instanceof RangeError) throw new ParseError('too_large', 'This spreadsheet is too large to be read.');
    throw new ParseError('corrupt', 'This spreadsheet seems to be damaged and could not be opened.');
  }
  ctx.checkTime();
  if (sheetRows) ctx.note('This spreadsheet is very large; only its first rows were read.');

  const budget = { left: ctx.limits.maxSheetCells, cut: false };
  const out = [];
  const sheetsMeta = [];
  const workbookSheets = workbook.Workbook?.Sheets ?? [];
  for (const [index, name] of workbook.SheetNames.entries()) {
    ctx.checkTime();
    const sheet = workbook.Sheets[name];
    const hidden = Number(workbookSheets[index]?.Hidden ?? 0) > 0 || odfHidden.has(name);
    const title = `### Sheet: ${String(name).replace(/[\r\n]+/g, ' ')}${hidden ? ' (hidden)' : ''}`;
    if (!sheet || sheet['!type'] === 'chart') {
      out.push(title + '\n(This sheet holds a chart.)');
      sheetsMeta.push({ name, hidden, cells: 0 });
      continue;
    }
    const { text, cells } = sheetToText(sheet, budget, ctx);
    out.push(title + '\n' + (text || '(empty)'));
    sheetsMeta.push({ name, hidden, cells });
  }
  if (budget.cut) {
    ctx.note(`This spreadsheet has more than ${formatCount(ctx.limits.maxSheetCells)} filled cells; only the first ones are shown.`);
  }
  if (sheetsMeta.some((sheet) => sheet.hidden)) ctx.note('Some sheets are hidden in the workbook; they are marked "(hidden)".');

  if (zip) {
    const charts = zip.entries.filter((entry) => /^xl\/charts\/chart[^/]*\.xml$/i.test(entry.name));
    charts.sort((a, b) => a.name.localeCompare(b.name, 'en', { numeric: true }));
    for (const [index, entry] of charts.entries()) {
      try {
        const text = chartToText(parseXml(zip.read(entry.name), { ctx }), `Chart ${index + 1}`);
        if (text) out.push(text);
      } catch (error) {
        if (error instanceof ParseError && error.code === 'timeout') throw error;
      }
    }
    const media = zip.entries.filter((entry) => /^(xl\/media\/|Pictures\/)/i.test(entry.name));
    await sendPictures(
      ctx,
      media.map((entry, number) => ({
        key: entry.name,
        size: entry.size,
        label: `Picture ${number + 1}`,
        load: () => zip.read(entry.name, 20 * 1024 * 1024),
      }))
    );
  }

  return {
    kind: 'sheet',
    text: compactText(out.join('\n\n')) || '(This spreadsheet is empty.)',
    meta: { sheets: sheetsMeta },
  };
}

function countCells(bytes) {
  const text = bytes.toString('latin1');
  let cells = 0;
  let rows = 0;
  for (const match of text.matchAll(/<(?:[\w-]+:)?(c|row|table-cell|table-row)[\s>/]/g)) {
    if (match[1] === 'c' || match[1] === 'table-cell') cells += 1;
    else rows += 1;
  }
  return { cells, rows };
}

function cellText(cell) {
  if (!cell) return '';
  if (cell.w !== undefined && cell.w !== null) return String(cell.w);
  if (cell.v === undefined || cell.v === null) return '';
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

function csvCell(value) {
  return /[",\n\r]/.test(value) ? '"' + value.replace(/"/g, '""') + '"' : value;
}

/** CSV of the used area. A very sparse sheet becomes a list of addresses instead. */
function sheetToText(sheet, budget, ctx) {
  const rows = sheet['!data'] ?? [];
  let minRow = Infinity;
  let maxRow = -1;
  let minCol = Infinity;
  let maxCol = -1;
  let filled = 0;
  for (const rowKey in rows) {
    const row = rows[rowKey];
    if (!row) continue;
    for (const colKey in row) {
      if (cellText(row[colKey]) === '') continue;
      const r = Number(rowKey);
      const c = Number(colKey);
      filled += 1;
      if (r < minRow) minRow = r;
      if (r > maxRow) maxRow = r;
      if (c < minCol) minCol = c;
      if (c > maxCol) maxCol = c;
    }
  }
  if (!filled) return { text: '', cells: 0 };
  const width = maxCol - minCol + 1;
  const area = (maxRow - minRow + 1) * width;

  const lines = [];
  if (area > Math.max(filled * 10, 50_000) || width > 1000) {
    // Few cells spread over a huge area: list them by address.
    for (const rowKey in rows) {
      const row = rows[rowKey];
      if (!row) continue;
      for (const colKey in row) {
        const value = cellText(row[colKey]);
        if (value === '') continue;
        if (budget.left <= 0) {
          budget.cut = true;
          return { text: lines.join('\n'), cells: filled };
        }
        budget.left -= 1;
        lines.push(`${XLSX.utils.encode_cell({ r: Number(rowKey), c: Number(colKey) })}: ${value.replace(/\n/g, ' ')}`);
      }
    }
    return { text: '(Cells listed by address, because they are spread far apart.)\n' + lines.join('\n'), cells: filled };
  }

  for (let r = minRow; r <= maxRow; r += 1) {
    if (budget.left <= 0) {
      budget.cut = true;
      break;
    }
    if ((r & 1023) === 0) ctx.checkTime();
    const row = rows[r];
    const cells = new Array(width);
    let used = 0;
    for (let c = minCol; c <= maxCol; c += 1) {
      const value = row ? cellText(row[c]) : '';
      if (value !== '') used += 1;
      cells[c - minCol] = csvCell(value);
    }
    budget.left -= Math.max(used, 1);
    lines.push(cells.join(','));
  }
  return { text: lines.join('\n'), cells: filled };
}

/** Names of OpenDocument tables whose style hides them; the library does not report these. */
function hiddenOdfTables(bytes) {
  const xml = bytes.toString('utf8', 0, Math.min(bytes.length, 64 * 1024 * 1024));
  const hiddenStyles = new Set();
  for (const match of xml.matchAll(/<style:style\b([^>]{0,2000})>(?:(?!<\/style:style>)[\s\S]){0,2000}?table:display="false"/g)) {
    const name = /style:name="([^"]*)"/.exec(match[1])?.[1];
    if (name) hiddenStyles.add(name);
  }
  const names = new Set();
  if (!hiddenStyles.size) return names;
  for (const match of xml.matchAll(/<table:table\b([^>]{0,2000})>/g)) {
    const style = /table:style-name="([^"]*)"/.exec(match[1])?.[1];
    const name = /table:name="([^"]*)"/.exec(match[1])?.[1];
    if (name && hiddenStyles.has(style)) names.add(decodeXmlText(name));
  }
  return names;
}

function decodeXmlText(text) {
  return text.replace(/&(lt|gt|quot|apos|amp);/g, (_, entity) => ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' })[entity]);
}
