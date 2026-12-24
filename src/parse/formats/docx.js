import { OfficePackage } from '../ooxml.js';
import { kid, kids, elements, find, findAll, ownText, textOf } from '../xml.js';
import { chartToText } from '../charts.js';
import { smartArtText } from './pptx.js';
import { compactText, markdownTable, joinBlocks } from '../text-util.js';
import { sendPictures } from '../media.js';
import { ParseError } from '../errors.js';

// Word (.docx, .docm): the body in reading order with headings, lists and tables,
// then footnotes, comments, headers and footers. Charts become tables.

const SKIP = new Set(['w:rPr', 'w:sectPrChange', 'w:rPrChange', 'w:pPrChange', 'w:tblPrChange']);
const skip = (name) => SKIP.has(name);

// Elements whose children are read as if they stood in place of the element.
const TRANSPARENT = new Set([
  'w:hyperlink', 'w:ins', 'w:moveTo', 'w:smartTag', 'w:customXml', 'w:fldSimple', 'w:bdo', 'w:dir',
  'w:sdtContent', 'mc:AlternateContent', 'mc:Choice', 'mc:Fallback', 'w:r', 'm:oMathPara', 'm:oMath', 'm:r',
]);

const BULLET_FORMATS = new Set(['bullet', 'none', '']);

export async function parse(input, ctx) {
  const pkg = new OfficePackage(input.bytes, ctx);
  const main = pkg.mainPart('word/document.xml');
  const document = pkg.xml(main, { skip });
  if (!document) throw new ParseError('corrupt', 'This file seems to be damaged and could not be opened.');

  const writer = new WordWriter(pkg, ctx, main);
  writer.loadStyles();
  const body = kid(document, 'w:body') ?? document;
  const blocks = writer.renderBlocks(body, main);

  const sections = [joinBlocks(blocks)];
  if (writer.footnoteText.length) sections.push('Footnotes:\n' + writer.footnoteText.join('\n'));
  writer.renderUnreferencedComments();
  if (writer.commentText.length) sections.push('Comments:\n' + writer.commentText.join('\n'));
  const headersFooters = writer.renderHeadersAndFooters(document);
  if (headersFooters) sections.push(headersFooters);

  await sendPictures(ctx, writer.pictures);
  const text = compactText(sections.filter(Boolean).join('\n\n'));
  return {
    kind: 'docx',
    text: text || '(This document has no text.)',
    meta: { pictures: writer.pictures.length, charts: writer.chartCount },
  };
}

class WordWriter {
  constructor(pkg, ctx, main) {
    this.pkg = pkg;
    this.ctx = ctx;
    this.main = main;
    this.styles = new Map();
    this.numbering = new Map();
    this.counters = new Map();
    this.footnotes = null;
    this.endnotes = null;
    this.comments = null;
    this.noteNumbers = new Map();
    this.footnoteText = [];
    this.commentNumbers = new Map();
    this.commentText = [];
    this.pictures = [];
    this.pictureNumbers = new Map();
    this.chartCount = 0;
    this.depth = 0;
  }

  loadStyles() {
    const stylesPart = this.pkg.relOfType(this.main, 'styles');
    const styles = stylesPart ? this.safeXml(stylesPart) : null;
    for (const style of kids(styles, 'w:style')) {
      const pPr = kid(style, 'w:pPr');
      this.styles.set(style.attrs['w:styleId'], {
        name: String(kid(style, 'w:name')?.attrs['w:val'] ?? ''),
        basedOn: kid(style, 'w:basedOn')?.attrs['w:val'],
        outline: kid(pPr, 'w:outlineLvl')?.attrs['w:val'],
        numPr: kid(pPr, 'w:numPr'),
      });
    }
    const numberingPart = this.pkg.relOfType(this.main, 'numbering');
    const numbering = numberingPart ? this.safeXml(numberingPart) : null;
    const abstract = new Map();
    for (const item of kids(numbering, 'w:abstractNum')) {
      const levels = new Map();
      for (const level of kids(item, 'w:lvl')) {
        levels.set(Number(level.attrs['w:ilvl']), {
          format: kid(level, 'w:numFmt')?.attrs['w:val'] ?? 'bullet',
          start: Number(kid(level, 'w:start')?.attrs['w:val'] ?? 1),
        });
      }
      abstract.set(item.attrs['w:abstractNumId'], levels);
    }
    for (const num of kids(numbering, 'w:num')) {
      const levels = abstract.get(kid(num, 'w:abstractNumId')?.attrs['w:val']);
      if (levels) this.numbering.set(num.attrs['w:numId'], levels);
    }
  }

  safeXml(part) {
    try {
      return this.pkg.xml(part, { skip });
    } catch (error) {
      if (error instanceof ParseError && !['timeout', 'too_large'].includes(error.code)) {
        this.ctx.note('A part of this document could not be read.');
        return null;
      }
      throw error;
    }
  }

  /** Block-level content of a body, cell, text box, note or header. */
  renderBlocks(container, part) {
    this.depth += 1;
    const out = [];
    try {
      if (this.depth > 20) return [textOf(container, 'w:t')];
      for (const node of elements(container)) {
        this.ctx.checkTime();
        if (node.name === 'w:p') out.push(...this.renderParagraph(node, part));
        else if (node.name === 'w:tbl') out.push(this.renderTable(node, part));
        else if (['w:sdt', 'w:customXml', 'w:sdtContent', 'mc:AlternateContent', 'mc:Choice', 'mc:Fallback', 'w:ins', 'w:moveTo'].includes(node.name)) {
          out.push(...this.renderBlocks(node.name === 'w:sdt' ? kid(node, 'w:sdtContent') : node, part));
        }
      }
    } finally {
      this.depth -= 1;
    }
    return out.filter((block) => block && block.trim());
  }

  styleChain(styleId) {
    const chain = [];
    let current = styleId;
    for (let guard = 0; current && guard < 20; guard += 1) {
      const style = this.styles.get(current);
      if (!style) break;
      chain.push(style);
      current = style.basedOn;
    }
    return chain;
  }

  headingLevel(pPr) {
    const own = kid(pPr, 'w:outlineLvl')?.attrs['w:val'];
    if (own !== undefined && Number(own) < 9) return Number(own) + 1;
    const styleId = kid(pPr, 'w:pStyle')?.attrs['w:val'];
    if (!styleId) return 0;
    const named = /^heading\s*([1-9])$/i.exec(styleId);
    for (const style of this.styleChain(styleId)) {
      const byName = /^heading\s*([1-9])$/i.exec(style.name);
      if (byName) return Number(byName[1]);
      if (/^title$/i.test(style.name)) return 1;
      if (style.outline !== undefined && Number(style.outline) < 9) return Number(style.outline) + 1;
    }
    if (named) return Number(named[1]);
    return /^title$/i.test(styleId) ? 1 : 0;
  }

  listPrefix(pPr) {
    let numPr = kid(pPr, 'w:numPr');
    if (!numPr) {
      const styleId = kid(pPr, 'w:pStyle')?.attrs['w:val'];
      numPr = this.styleChain(styleId).find((style) => style.numPr)?.numPr ?? null;
    }
    const numId = kid(numPr, 'w:numId')?.attrs['w:val'];
    if (!numPr || !numId || numId === '0') return null;
    const level = Math.min(Number(kid(numPr, 'w:ilvl')?.attrs['w:val'] ?? 0) || 0, 8);
    const definition = this.numbering.get(numId)?.get(level) ?? { format: 'bullet', start: 1 };
    const indent = '  '.repeat(level);
    if (BULLET_FORMATS.has(definition.format)) return indent + '- ';
    const counters = this.counters.get(numId) ?? [];
    counters[level] = (counters[level] ?? definition.start - 1) + 1;
    counters.length = level + 1;
    this.counters.set(numId, counters);
    return indent + formatNumber(counters[level], definition.format) + '. ';
  }

  /** @returns {string[]} the paragraph, then text boxes, charts and diagrams it anchors */
  renderParagraph(paragraph, part) {
    const pPr = kid(paragraph, 'w:pPr');
    const extras = [];
    const state = { fields: [], text: '' };
    this.renderInline(paragraph, part, state, extras);
    let text = state.text.trim();
    if (pPr) for (const sectPr of kids(pPr, 'w:sectPr')) this.collectSection(sectPr);
    if (text) {
      const level = this.headingLevel(pPr);
      if (level) text = '#'.repeat(level) + ' ' + text.replace(/\n+/g, ' ');
      else {
        const prefix = this.listPrefix(pPr);
        if (prefix) text = prefix + text;
      }
    }
    return [text, ...extras];
  }

  renderInline(node, part, state, extras) {
    for (const child of elements(node)) {
      const name = child.name;
      const inCode = state.fields.length && state.fields[state.fields.length - 1] === 'code';
      if (name === 'w:fldChar') {
        const type = child.attrs['w:fldCharType'];
        if (type === 'begin') state.fields.push('code');
        else if (type === 'separate' && state.fields.length) state.fields[state.fields.length - 1] = 'result';
        else if (type === 'end') state.fields.pop();
        continue;
      }
      if (name === 'w:t' || name === 'm:t') {
        if (!inCode) state.text += ownText(child);
      } else if (name === 'w:tab' || name === 'w:ptab') {
        if (!inCode) state.text += '\t';
      } else if (name === 'w:br' || name === 'w:cr') {
        if (!inCode) state.text += '\n';
      } else if (name === 'w:noBreakHyphen') {
        state.text += '-';
      } else if (name === 'w:footnoteReference' || name === 'w:endnoteReference') {
        state.text += this.noteReference(child, name === 'w:endnoteReference' ? 'endnotes' : 'footnotes');
      } else if (name === 'w:commentReference') {
        state.text += this.commentReference(child.attrs['w:id']);
      } else if (name === 'w:drawing') {
        state.text += this.renderDrawing(child, part, extras);
      } else if (name === 'w:pict' || name === 'w:object') {
        state.text += this.renderVml(child, part, extras);
      } else if (name === 'w:sdt') {
        this.renderInline(kid(child, 'w:sdtContent') ?? child, part, state, extras);
      } else if (TRANSPARENT.has(name) || name.startsWith('m:')) {
        this.renderInline(child, part, state, extras);
      }
      // Everything else (deleted text, field codes, properties) is left out.
    }
  }

  pictureMarker(target, alt) {
    if (!target) return '';
    const key = target.toLowerCase();
    if (!this.pictureNumbers.has(key)) {
      const number = this.pictureNumbers.size + 1;
      this.pictureNumbers.set(key, number);
      const picture = this.pkg.picture(target, `Picture ${number}`);
      if (picture) this.pictures.push(picture);
    }
    const label = `Picture ${this.pictureNumbers.get(key)}`;
    return alt ? `[${label}: ${alt.replace(/\s+/g, ' ').trim()}]` : `[${label}]`;
  }

  renderDrawing(drawing, part, extras) {
    const rels = this.pkg.rels(part);
    const docPr = find(drawing, 'wp:docPr');
    const alt = docPr?.attrs.descr || docPr?.attrs.title || '';
    const isTextBox = (element) => element.name === 'w:txbxContent';
    let marker = '';

    for (const box of findAll(drawing, 'w:txbxContent', isTextBox)) {
      const blocks = this.renderBlocks(box, part);
      if (blocks.length) extras.push('[Text box]\n' + blocks.join('\n'));
    }
    for (const blip of findAll(drawing, 'a:blip', isTextBox)) {
      const rel = rels.get(blip.attrs['r:embed']);
      if (rel?.target) marker += this.pictureMarker(rel.target, alt);
    }
    const chart = find(drawing, 'c:chart', isTextBox);
    if (chart) {
      const rel = rels.get(chart.attrs['r:id']);
      const chartRoot = rel?.target ? this.safeXml(rel.target) : null;
      if (chartRoot) {
        this.chartCount += 1;
        const text = chartToText(chartRoot, `Chart ${this.chartCount}`);
        if (text) extras.push(text);
      }
    }
    const extended = find(drawing, 'a:graphicData', isTextBox);
    if (extended && !chart && String(extended.attrs.uri ?? '').includes('chartex')) {
      const id = find(extended, ['cx:chart'])?.attrs['r:id'];
      const rel = id ? rels.get(id) : null;
      const chartRoot = rel?.target ? this.safeXml(rel.target) : null;
      if (chartRoot) {
        this.chartCount += 1;
        extras.push(chartToText(chartRoot, `Chart ${this.chartCount}`));
      }
    }
    const diagram = find(drawing, 'dgm:relIds', isTextBox);
    if (diagram) {
      const rel = rels.get(diagram.attrs['r:dm']);
      const data = rel?.target ? this.safeXml(rel.target) : null;
      const text = data ? smartArtText(data) : '';
      if (text) extras.push('[Diagram]\n' + text);
    }
    return marker;
  }

  renderVml(node, part, extras) {
    const rels = this.pkg.rels(part);
    let marker = '';
    for (const box of findAll(node, 'w:txbxContent', (element) => element.name === 'w:txbxContent')) {
      const blocks = this.renderBlocks(box, part);
      if (blocks.length) extras.push('[Text box]\n' + blocks.join('\n'));
    }
    for (const image of findAll(node, 'v:imagedata')) {
      const rel = rels.get(image.attrs['r:id']);
      if (rel?.target) marker += this.pictureMarker(rel.target, image.attrs['o:title'] ?? '');
    }
    return marker;
  }

  renderTable(table, part) {
    const rows = [];
    for (const row of findRows(table)) {
      const cells = [];
      for (const cell of findCells(row)) {
        const tcPr = kid(cell, 'w:tcPr');
        const span = Math.min(Math.max(Number(kid(tcPr, 'w:gridSpan')?.attrs['w:val'] ?? 1) || 1, 1), 64);
        const vMerge = kid(tcPr, 'w:vMerge');
        const continued = vMerge && vMerge.attrs['w:val'] !== 'restart';
        cells.push(continued ? '' : this.renderBlocks(cell, part).join('\n'));
        for (let extra = 1; extra < span; extra += 1) cells.push('');
      }
      rows.push(cells);
    }
    if (!rows.length) return '';
    // A table with one cell is a layout box, not data.
    if (rows.length === 1 && rows[0].filter(Boolean).length <= 1) return rows[0].join('');
    return markdownTable(rows);
  }

  noteReference(reference, kind) {
    const id = reference.attrs['w:id'];
    if (this[kind] === null) {
      const target = this.pkg.relOfType(this.main, kind);
      const root = target ? this.safeXml(target) : null;
      this[kind] = { part: target, map: new Map(kids(root, kind === 'footnotes' ? 'w:footnote' : 'w:endnote').map((note) => [note.attrs['w:id'], note])) };
    }
    const key = kind + ':' + id;
    if (!this.noteNumbers.has(key)) {
      const number = this.noteNumbers.size + 1;
      this.noteNumbers.set(key, number);
      const note = this[kind].map.get(id);
      if (note) {
        const text = this.renderBlocks(note, this[kind].part).join(' ').replace(/\s+/g, ' ').trim();
        this.footnoteText.push(`[^${number}]: ${text}`);
      }
    }
    return `[^${this.noteNumbers.get(key)}]`;
  }

  loadComments() {
    if (this.comments !== null) return;
    const target = this.pkg.relOfType(this.main, 'comments');
    const root = target ? this.safeXml(target) : null;
    this.comments = { part: target, map: new Map(kids(root, 'w:comment').map((comment) => [comment.attrs['w:id'], comment])) };
  }

  commentReference(id) {
    this.loadComments();
    if (!this.commentNumbers.has(id)) {
      const number = this.commentNumbers.size + 1;
      this.commentNumbers.set(id, number);
      const comment = this.comments.map.get(id);
      if (comment) this.commentText.push(this.formatComment(number, comment));
    }
    return `[comment ${this.commentNumbers.get(id)}]`;
  }

  formatComment(number, comment) {
    const author = comment.attrs['w:author'] ? ` ${comment.attrs['w:author']}:` : '';
    const text = this.renderBlocks(comment, this.comments.part).join(' ').replace(/\s+/g, ' ').trim();
    return `[comment ${number}]${author} ${text}`;
  }

  renderUnreferencedComments() {
    this.loadComments();
    for (const [id, comment] of this.comments.map) {
      if (this.commentNumbers.has(id)) continue;
      const number = this.commentNumbers.size + 1;
      this.commentNumbers.set(id, number);
      this.commentText.push(this.formatComment(number, comment));
    }
  }

  collectSection(sectPr) {
    this.sections ??= [];
    this.sections.push(sectPr);
  }

  renderHeadersAndFooters(document) {
    const body = kid(document, 'w:body');
    const sections = [...(this.sections ?? []), ...kids(body, 'w:sectPr')];
    const rels = this.pkg.rels(this.main);
    const seen = new Set();
    const lines = [];
    for (const sectPr of sections) {
      for (const reference of elements(sectPr)) {
        const kind = reference.name === 'w:headerReference' ? 'Header' : reference.name === 'w:footerReference' ? 'Footer' : '';
        if (!kind) continue;
        const target = rels.get(reference.attrs['r:id'])?.target;
        if (!target || seen.has(target)) continue;
        seen.add(target);
        const root = this.safeXml(target);
        const text = root ? this.renderBlocks(root, target).join('\n').trim() : '';
        const line = `${kind}: ${text.replace(/\n+/g, ' / ')}`;
        if (text && !lines.includes(line)) lines.push(line);
      }
    }
    return lines.join('\n');
  }
}

function findRows(table) {
  const rows = [];
  for (const child of elements(table)) {
    if (child.name === 'w:tr') rows.push(child);
    else if (['w:sdt', 'w:sdtContent', 'w:customXml', 'w:ins'].includes(child.name)) rows.push(...findRows(child));
  }
  return rows;
}

function findCells(row) {
  const cells = [];
  for (const child of elements(row)) {
    if (child.name === 'w:tc') cells.push(child);
    else if (['w:sdt', 'w:sdtContent', 'w:customXml', 'w:ins'].includes(child.name)) cells.push(...findCells(child));
  }
  return cells;
}

function formatNumber(value, format) {
  if (format === 'lowerLetter' || format === 'upperLetter') {
    let n = value;
    let letters = '';
    while (n > 0) {
      letters = String.fromCharCode(97 + ((n - 1) % 26)) + letters;
      n = Math.floor((n - 1) / 26);
    }
    return format === 'upperLetter' ? letters.toUpperCase() : letters;
  }
  if (format === 'lowerRoman' || format === 'upperRoman') {
    const roman = toRoman(value);
    return format === 'upperRoman' ? roman.toUpperCase() : roman;
  }
  return String(value);
}

function toRoman(value) {
  const table = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let n = Math.min(value, 3999);
  let out = '';
  for (const [size, letters] of table) {
    while (n >= size) {
      out += letters;
      n -= size;
    }
  }
  return out || String(value);
}
