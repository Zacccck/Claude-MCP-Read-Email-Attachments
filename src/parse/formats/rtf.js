import { decoderFor, codePageLabel } from '../charset.js';
import { compactText, markdownTable } from '../text-util.js';
import { ParseError } from '../errors.js';

// A small RTF reader: text, code pages and Unicode escapes, paragraphs, tabs and
// tables. Fonts, colours, pictures, objects and unknown \* groups are left out, and
// so is text marked hidden (\v).

export async function parse(input, ctx) {
  const { text, hidden } = rtfToText(input.bytes, ctx);
  if (hidden) ctx.note('Some text in this file is marked hidden; it was left out.');
  return { kind: 'rtf', text: text || '(This document has no text.)', meta: {} };
}

const SKIP_DESTINATIONS = new Set([
  'colortbl', 'stylesheet', 'info', 'pict', 'objdata', 'objclass', 'themedata', 'colorschememapping',
  'datastore', 'latentstyles', 'listtable', 'listoverridetable', 'rsidtbl', 'generator', 'xmlnstbl', 'mmathPr',
  'pgdsctbl', 'filetbl', 'revtbl', 'fldinst', 'sp', 'shppict', 'nonshppict', 'blipuid', 'xe', 'tc', 'pntxta',
  'pntxtb', 'bkmkstart', 'bkmkend', 'atnid', 'atnauthor', 'atndate', 'picprop', 'falt', 'panose', 'template',
  'operator', 'author', 'title', 'subject', 'keywords', 'comment', 'doccomm', 'company', 'category', 'wgrffmtfilter',
  'passwordhash', 'protusertbl', 'userprops', 'docvar', 'ftnsep', 'ftnsepc', 'aftnsep', 'aftnsepc', 'htmltag', 'mhtmltag',
  'xmlopen', 'xmlclose', 'formfield', 'datafield', 'listpicture', 'background', 'svb', 'sv', 'sn',
]);

const SYMBOLS = {
  tab: '\t', line: '\n', page: '\n', sect: '\n', emdash: '\u2014', endash: '\u2013', bullet: '\u2022',
  lquote: '\u2018', rquote: '\u2019', ldblquote: '\u201c', rdblquote: '\u201d', emspace: ' ', enspace: ' ',
  qmspace: ' ', zwj: '', zwnj: '', ltrmark: '', rtlmark: '',
};

const CHARSET_CODEPAGES = {
  128: 932, 129: 949, 130: 1361, 134: 936, 136: 950, 161: 1253, 162: 1254, 163: 1258, 177: 1255,
  178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250,
};

const MAX_GROUPS = 5000;

/**
 * @param {Buffer|string} source
 * @returns {{ text: string, hidden: boolean }}
 */
export function rtfToText(source, ctx) {
  const data = typeof source === 'string' ? source : source.toString('latin1');
  if (!data.trimStart().startsWith('{\\rtf')) throw new ParseError('corrupt', 'This file seems to be damaged and could not be opened.');

  const fonts = new Map();
  let documentCodePage = 1252;
  let defaultFont = null;
  let state = { skip: false, uc: 1, font: null, hidden: false, fonttbl: false, intbl: false };
  const stack = [];
  let overflow = 0;
  let groupStart = false;

  const out = [];
  let line = '';
  let cells = [];
  let rows = [];
  let pendingBytes = [];
  let skipCount = 0;
  let sawHidden = false;
  let fontDef = null;

  const codePage = () => {
    const font = fonts.get(state.font ?? defaultFont);
    if (font?.cpg) return font.cpg;
    if (font?.charset !== undefined && CHARSET_CODEPAGES[font.charset]) return CHARSET_CODEPAGES[font.charset];
    return documentCodePage;
  };
  const flushBytes = () => {
    if (!pendingBytes.length) return;
    const decoder = decoderFor(codePageLabel(codePage()) || 'windows-1252') ?? new TextDecoder('windows-1252');
    emit(decoder.decode(Uint8Array.from(pendingBytes)));
    pendingBytes = [];
  };
  const emit = (text) => {
    if (state.skip || state.fonttbl) return;
    if (state.hidden) {
      if (text.trim()) sawHidden = true;
      return;
    }
    line += text;
  };
  const flushTable = () => {
    if (cells.length) {
      rows.push(cells);
      cells = [];
    }
    if (!rows.length) return;
    out.push(rows.length > 1 || rows[0].length > 1 ? markdownTable(rows) : rows[0].join(''));
    rows = [];
  };
  const endParagraph = () => {
    if (state.intbl) {
      line += '\n';
      return;
    }
    flushTable();
    out.push(line);
    line = '';
  };

  let index = 0;
  const length = data.length;
  let steps = 0;
  while (index < length) {
    if ((++steps & 0xffff) === 0) ctx?.checkTime();
    const char = data[index];
    if (char === '{') {
      flushBytes();
      if (stack.length >= MAX_GROUPS) overflow += 1;
      else stack.push(state);
      state = { ...state };
      groupStart = true;
      index += 1;
      continue;
    }
    if (char === '}') {
      flushBytes();
      if (overflow) overflow -= 1;
      else if (stack.length) {
        if (state.fonttbl && fontDef !== null && !stack[stack.length - 1].fonttbl) fontDef = null;
        state = stack.pop();
      }
      groupStart = false;
      index += 1;
      continue;
    }
    if (char === '\\') {
      const next = data[index + 1];
      if (next === "'") {
        const value = parseInt(data.slice(index + 2, index + 4), 16);
        index += 4;
        if (skipCount > 0) {
          skipCount -= 1;
          continue;
        }
        if (Number.isFinite(value) && !state.skip) pendingBytes.push(value);
        continue;
      }
      if (next === '*') {
        index += 2;
        // An unknown destination that readers may ignore.
        const match = /^\\([a-zA-Z]+)/.exec(data.slice(index, index + 40));
        if (!match || !['fldrslt', 'shptxt', 'listtext', 'pntext', 'shpinst', 'nesttableprops', 'ud', 'upr'].includes(match[1])) {
          state.skip = true;
        }
        continue;
      }
      if (/[a-zA-Z]/.test(next ?? '')) {
        const match = /^\\([a-zA-Z]{1,32})(-?\d{1,10})? ?/.exec(data.slice(index, index + 48));
        const word = match[1];
        const param = match[2] !== undefined ? Number(match[2]) : null;
        index += match[0].length;
        const atStart = groupStart;
        groupStart = false;
        if (word !== 'u' && word !== 'bin') flushBytes();
        handleWord(word, param, atStart);
        continue;
      }
      // Control symbols.
      index += 2;
      flushBytes();
      if (next === '\\' || next === '{' || next === '}') emit(next);
      else if (next === '~') emit('\u00a0');
      else if (next === '_') emit('-');
      else if (next === '\n' || next === '\r') endParagraph();
      continue;
    }
    if (char === '\r' || char === '\n') {
      index += 1;
      continue;
    }
    groupStart = false;
    // Plain text, possibly raw 8-bit bytes in the document code page.
    let end = index;
    while (end < length && !'\\{}\r\n'.includes(data[end])) end += 1;
    let chunk = data.slice(index, end);
    index = end;
    if (skipCount > 0) {
      const dropped = Math.min(skipCount, chunk.length);
      chunk = chunk.slice(dropped);
      skipCount -= dropped;
    }
    if (state.fonttbl) {
      continue;
    }
    if (!chunk) continue;
    if (/[\x80-\xff]/.test(chunk)) {
      for (const c of chunk) pendingBytes.push(c.charCodeAt(0) & 0xff);
    } else {
      flushBytes();
      emit(chunk);
    }
  }
  flushBytes();
  if (line) {
    state.intbl = false;
    endParagraph();
  }
  flushTable();

  function handleWord(word, param, atStart) {
    if (state.skip) {
      if (word === 'bin' && param > 0) index += param;
      return;
    }
    if (atStart && SKIP_DESTINATIONS.has(word)) {
      state.skip = true;
      return;
    }
    switch (word) {
      case 'fonttbl':
        state.fonttbl = true;
        return;
      case 'f':
        if (state.fonttbl) {
          fontDef = param;
          if (!fonts.has(param)) fonts.set(param, {});
        } else state.font = param;
        return;
      case 'fcharset':
        if (state.fonttbl && fontDef !== null) fonts.get(fontDef).charset = param;
        return;
      case 'cpg':
        if (state.fonttbl && fontDef !== null) fonts.get(fontDef).cpg = param;
        return;
      case 'ansicpg':
        if (param > 0) documentCodePage = param;
        return;
      case 'deff':
        defaultFont = param;
        return;
      case 'uc':
        state.uc = Math.max(0, Math.min(param ?? 1, 10));
        return;
      case 'u': {
        flushBytes();
        let code = param ?? 0;
        if (code < 0) code += 65536;
        emit(String.fromCharCode(code));
        skipCount = state.uc;
        return;
      }
      case 'bin':
        if (param > 0) index += param;
        return;
      case 'v':
        state.hidden = param !== 0;
        return;
      case 'par':
        endParagraph();
        return;
      case 'pard':
        state.intbl = false;
        return;
      case 'intbl':
        state.intbl = true;
        return;
      case 'cell':
        cells.push(line.trim());
        line = '';
        return;
      case 'nestcell':
        line += ' / ';
        return;
      case 'row':
        rows.push(cells);
        cells = [];
        line = '';
        return;
      case 'nestrow':
        line += ' ';
        return;
      default:
        if (SYMBOLS[word] !== undefined) emit(SYMBOLS[word]);
    }
  }

  return { text: compactText(out.join('\n')), hidden: sawHidden };
}

const LZFU_PREBUFFER =
  '{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript ' +
  '\\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par ' +
  '\\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx';

/**
 * Compressed RTF of Outlook messages (MS-OXRTFCP). Output is capped and counted.
 * @returns {Buffer}
 */
export function decompressRtf(bytes, ctx, maxBytes = ctx.limits.maxEntryBytes) {
  if (bytes.length < 16) throw new ParseError('corrupt', 'The message body seems to be damaged.');
  const compressedSize = bytes.readUInt32LE(0);
  const type = bytes.readUInt32LE(8);
  const end = Math.min(bytes.length, compressedSize + 4);
  if (type === 0x414c454d) {
    const raw = bytes.subarray(16, Math.min(end, 16 + maxBytes));
    ctx.takeExpanded(raw.length);
    return Buffer.from(raw);
  }
  if (type !== 0x75465a4c) throw new ParseError('corrupt', 'The message body seems to be damaged.');
  const dictionary = Buffer.alloc(4096);
  dictionary.write(LZFU_PREBUFFER, 0, 'latin1');
  let write = LZFU_PREBUFFER.length;
  const output = [];
  let total = 0;
  let chunk = Buffer.alloc(65536);
  let used = 0;
  const put = (value) => {
    if (used === chunk.length) {
      output.push(chunk);
      chunk = Buffer.alloc(65536);
      used = 0;
    }
    chunk[used++] = value;
    dictionary[write] = value;
    write = (write + 1) & 0xfff;
    total += 1;
  };
  let at = 16;
  outer: while (at < end) {
    const control = bytes[at++];
    for (let bit = 0; bit < 8; bit += 1) {
      if (at >= end) break outer;
      if (control & (1 << bit)) {
        if (at + 1 >= end) break outer;
        const token = bytes.readUInt16BE(at);
        at += 2;
        const offset = token >> 4;
        const count = (token & 0xf) + 2;
        if (offset === write) break outer;
        for (let step = 0; step < count; step += 1) put(dictionary[(offset + step) & 0xfff]);
      } else {
        put(bytes[at++]);
      }
      if (total > maxBytes) throw new ParseError('too_large', 'The message body is too large to be read.');
    }
  }
  output.push(chunk.subarray(0, used));
  ctx.takeExpanded(total);
  return Buffer.concat(output);
}
