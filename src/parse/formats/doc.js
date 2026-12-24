import CFB from 'cfb';
import WordOleExtractor from 'word-extractor/lib/word-ole-extractor.js';
import BufferReader from 'word-extractor/lib/buffer-reader.js';
import { compactText, markdownTable, joinBlocks } from '../text-util.js';
import { ParseError } from '../errors.js';

// Word 97-2003 (.doc) through word-extractor. The body is rebuilt from the raw text
// pieces, so table cells (character 7) become Markdown tables instead of tabs.

const DAMAGED = 'This document seems to be damaged and could not be opened.';

export async function parse(input, ctx) {
  checkEncryption(input.bytes);
  const extractor = new WordOleExtractor();
  const reader = new BufferReader(input.bytes);
  let document;
  try {
    await reader.open();
    document = await extractor.extract(reader);
  } catch (error) {
    if (error instanceof ParseError) throw error;
    throw new ParseError('corrupt', DAMAGED);
  }
  ctx.checkTime();

  const pieces = [...(extractor._pieces ?? [])].sort((a, b) => a.startCp - b.startCp);
  const raw = pieces.map((piece) => piece.text).join('');
  const bodyLength = Number(extractor._boundaries?.ccpText) || raw.length;
  const body = renderBody(removeFields(raw.slice(0, bodyLength)), ctx);

  const get = (method, options = {}) => {
    try {
      return compactText(document[method]({ filterUnicode: false, ...options }) ?? '');
    } catch {
      return '';
    }
  };
  const sections = [body];
  const textboxes = get('getTextboxes', { includeHeadersAndFooters: false, includeBody: true });
  if (textboxes) sections.push('Text boxes:\n' + textboxes);
  const footnotes = get('getFootnotes');
  if (footnotes) sections.push('Footnotes:\n' + footnotes);
  const endnotes = get('getEndnotes');
  if (endnotes) sections.push('Endnotes:\n' + endnotes);
  const comments = get('getAnnotations');
  if (comments) sections.push('Comments:\n' + comments);
  const headers = get('getHeaders', { includeFooters: false });
  if (headers) sections.push('Header: ' + headers.replace(/\n+/g, ' / '));
  const footers = get('getFooters');
  if (footers) sections.push('Footer: ' + footers.replace(/\n+/g, ' / '));

  const text = compactText(sections.filter(Boolean).join('\n\n'));
  return { kind: 'doc', text: text || '(This document has no text.)', meta: {} };
}

function checkEncryption(bytes) {
  let stream;
  try {
    const container = CFB.read(bytes, { type: 'buffer' });
    stream = CFB.find(container, 'WordDocument')?.content;
  } catch {
    throw new ParseError('corrupt', DAMAGED);
  }
  if (!stream || stream.length < 32) throw new ParseError('corrupt', DAMAGED);
  const fib = Buffer.from(stream);
  if (fib.readUInt16LE(0) !== 0xa5ec) {
    throw new ParseError('unsupported', 'This is a very old Word format that cannot be read.');
  }
  const flags = fib.readUInt16LE(0x0a);
  if (flags & 0x0100) {
    throw new ParseError('encrypted', 'This Word document is protected with a password and cannot be opened.');
  }
}

/** Keeps the shown result of fields (character 19 code 20 result 21). */
function removeFields(text) {
  let out = text;
  for (let pass = 0; pass < 20; pass += 1) {
    // begin, code, then (if there is one) a separator and the result, end
    const next = out.replace(/\x13[^\x13\x14\x15]*(?:\x14([^\x13\x14\x15]*))?\x15/g, (_, result) => result ?? '');
    if (next === out) break;
    out = next;
  }
  return out.replace(/[\x13\x14\x15]/g, '');
}

/**
 * Paragraph marks (13) end paragraphs; character 7 ends a table cell, and a second 7
 * right after it ends the row.
 */
function renderBody(text, ctx) {
  const blocks = [];
  let paragraph = '';
  let cells = [];
  let rows = [];
  let inTable = false;
  let afterCell = false;
  let columns = 0;

  const flushTable = () => {
    if (cells.length) rows.push(cells);
    if (rows.length) blocks.push(rows.length === 1 && rows[0].length <= 1 ? rows[0].join('') : markdownTable(rows));
    rows = [];
    cells = [];
    inTable = false;
    columns = 0;
  };
  const endRow = (index) => {
    rows.push(cells);
    if (!columns) columns = cells.length;
    cells = [];
    afterCell = false;
    // The table goes on if the next cell ends before the next paragraph does.
    const nextCell = text.indexOf('\x07', index + 1);
    const nextParagraph = text.indexOf('\r', index + 1);
    if (nextCell < 0 || (nextParagraph >= 0 && nextParagraph < nextCell)) flushTable();
  };

  for (let index = 0; index < text.length; index += 1) {
    if ((index & 0xffff) === 0) ctx.checkTime();
    const char = text[index];
    if (char === '\x07') {
      // A second 7 ends the row, unless the row has fewer cells than the first row.
      if (afterCell && paragraph === '' && !(columns && cells.length < columns)) {
        endRow(index);
      } else {
        cells.push(paragraph.trim());
        paragraph = '';
        afterCell = true;
        inTable = true;
      }
      continue;
    }
    if (char === '\n' && afterCell && paragraph === '') {
      // Some writers end a table row with a line feed instead of a second 7.
      endRow(index);
      continue;
    }
    if (char === '\r') {
      if (inTable) paragraph += '\n';
      else {
        blocks.push(paragraph);
        paragraph = '';
      }
      afterCell = false;
      continue;
    }
    afterCell = false;
    if (char === '\x0b' || char === '\x0c' || char === '\x0e') paragraph += '\n';
    else if (char === '\x1e') paragraph += '-';
    else if (char === '\t' || char === '\n' || char >= ' ') paragraph += char;
  }
  if (inTable) flushTable();
  if (paragraph) blocks.push(paragraph);
  // Bullets typed as a symbol and a tab become Markdown list items.
  return joinBlocks(blocks.map((block) => block.trim().replace(/^[\u2022\u00b7\u25aa\u25e6\uf0b7\uf0a7]\s+/, '- ')));
}
