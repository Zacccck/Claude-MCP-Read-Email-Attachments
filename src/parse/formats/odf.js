import { ZipIndex } from '../zip.js';
import { parseXml, kid, kids, elements, find, findAll, ownText } from '../xml.js';
import { compactText, markdownTable, trimTable, joinBlocks } from '../text-util.js';
import { sendPictures } from '../media.js';
import { ParseError } from '../errors.js';

// OpenDocument text (.odt) and presentation (.odp): content.xml with headings,
// lists, tables, notes and frames. Spreadsheets (.ods) go through sheet.js.

const MAX_REPEAT = 200;

export async function parse(input, ctx) {
  const zip = new ZipIndex(input.bytes, ctx);
  const manifest = zip.read('META-INF/manifest.xml');
  if (manifest && manifest.includes('encryption-data')) {
    throw new ParseError('encrypted', 'This document is protected with a password and cannot be opened.');
  }
  const content = zip.read('content.xml');
  if (!content) throw new ParseError('corrupt', 'This file seems to be damaged and could not be opened.');
  const root = parseXml(content, { ctx, skip: (name) => name === 'office:automatic-styles' || name === 'office:font-face-decls' });
  const body = kid(root, 'office:body');
  const writer = new OdfWriter(zip, ctx);

  let text;
  let meta = {};
  const presentation = kid(body, 'office:presentation');
  if (presentation) {
    const slides = [];
    for (const [index, page] of kids(presentation, 'draw:page').entries()) {
      writer.label = `Slide ${index + 1}`;
      const frames = elements(page).filter((element) => element.name !== 'presentation:notes');
      const title = frames.find((frame) => frame.attrs['presentation:class'] === 'title');
      const titleText = title ? writer.blocks(title).join(' ').replace(/\s+/g, ' ') : '';
      const rest = frames.filter((frame) => frame !== title).flatMap((frame) => writer.blocks(frame));
      const notes = writer.blocks(kid(page, 'presentation:notes')).join('\n');
      const parts = [`## Slide ${index + 1}${titleText ? ': ' + titleText : ''}`, ...rest];
      if (notes) parts.push('Notes: ' + notes);
      slides.push(parts.join('\n\n'));
    }
    text = slides.join('\n\n');
    meta = { slides: slides.length };
  } else {
    writer.label = 'Picture';
    const blocks = writer.blocks(kid(body, 'office:text') ?? body);
    text = joinBlocks(blocks);
  }
  if (writer.notes.length) text += '\n\nFootnotes:\n' + writer.notes.join('\n');
  if (writer.comments.length) text += '\n\nComments:\n' + writer.comments.join('\n');

  await sendPictures(ctx, writer.pictures);
  return {
    kind: presentation ? 'odp' : 'odt',
    text: compactText(text) || '(This document has no text.)',
    meta,
  };
}

class OdfWriter {
  constructor(zip, ctx) {
    this.zip = zip;
    this.ctx = ctx;
    this.notes = [];
    this.comments = [];
    this.pictures = [];
    this.label = '';
    this.depth = 0;
    this.listLevel = -1;
  }

  blocks(node) {
    const out = [];
    if (!node) return out;
    this.depth += 1;
    try {
      if (this.depth > 40) return [findAll(node, 'text:p').map((p) => this.inline(p)).join(' ')];
      for (const child of elements(node)) {
        this.ctx.checkTime();
        switch (child.name) {
          case 'text:h': {
            const level = Math.min(Math.max(Number(child.attrs['text:outline-level'] ?? 1) || 1, 1), 6);
            const text = this.inline(child).trim();
            if (text) out.push('#'.repeat(level) + ' ' + text);
            break;
          }
          case 'text:p': {
            const extras = [];
            const text = this.inline(child, extras).trim();
            if (text) out.push(text);
            out.push(...extras);
            break;
          }
          case 'text:list':
            out.push(this.list(child));
            break;
          case 'table:table':
            out.push(this.table(child));
            break;
          case 'draw:frame':
          case 'draw:custom-shape':
          case 'draw:rect':
          case 'draw:g':
          case 'draw:text-box':
          case 'text:section':
          case 'text:soft-page-break':
          case 'office:text':
          case 'presentation:notes':
            out.push(...this.blocks(child));
            break;
          case 'draw:image':
            this.picture(child);
            out.push(...this.blocks(child));
            break;
          case 'office:annotation':
            this.annotation(child);
            break;
          default:
            break;
        }
      }
    } finally {
      this.depth -= 1;
    }
    return out.filter((block) => block && block.trim());
  }

  list(node) {
    this.listLevel += 1;
    const lines = [];
    try {
      for (const item of kids(node, 'text:list-item').concat(kids(node, 'text:list-header'))) {
        let first = true;
        for (const child of elements(item)) {
          if (child.name === 'text:list') {
            lines.push(this.list(child));
            continue;
          }
          const text = this.blocks({ children: [child] }).join(' ').trim();
          if (!text) continue;
          lines.push('  '.repeat(Math.min(this.listLevel, 8)) + (first ? '- ' : '  ') + text);
          first = false;
        }
      }
    } finally {
      this.listLevel -= 1;
    }
    return lines.join('\n');
  }

  table(node) {
    const rows = [];
    const rowNodes = [];
    const collect = (parent) => {
      for (const child of elements(parent)) {
        if (child.name === 'table:table-row') rowNodes.push(child);
        else if (/^table:table-(header-)?rows$|^table:table-row-group$/.test(child.name)) collect(child);
      }
    };
    collect(node);
    for (const row of rowNodes) {
      const cells = [];
      for (const cell of elements(row)) {
        if (cell.name !== 'table:table-cell' && cell.name !== 'table:covered-table-cell') continue;
        const text = cell.name === 'table:covered-table-cell' ? '' : this.blocks(cell).join('\n');
        const repeat = Math.min(Number(cell.attrs['table:number-columns-repeated'] ?? 1) || 1, text ? MAX_REPEAT : 1);
        for (let index = 0; index < repeat; index += 1) cells.push(text);
      }
      const repeat = Math.min(Number(row.attrs['table:number-rows-repeated'] ?? 1) || 1, cells.some(Boolean) ? MAX_REPEAT : 1);
      for (let index = 0; index < repeat; index += 1) rows.push(cells);
    }
    const trimmed = trimTable(rows);
    if (!trimmed.length) return '';
    if (trimmed.length === 1 && trimmed[0].length === 1) return trimmed[0][0];
    return markdownTable(trimmed);
  }

  inline(node, extras = []) {
    let text = '';
    for (const child of node.children) {
      if (typeof child === 'string') {
        text += child.replace(/\s+/g, ' ');
        continue;
      }
      switch (child.name) {
        case 'text:s':
          text += ' '.repeat(Math.min(Number(child.attrs['text:c'] ?? 1) || 1, 20));
          break;
        case 'text:tab':
          text += '\t';
          break;
        case 'text:line-break':
          text += '\n';
          break;
        case 'text:note': {
          const number = this.notes.length + 1;
          const body = this.blocks(kid(child, 'text:note-body')).join(' ').replace(/\s+/g, ' ').trim();
          this.notes.push(`[^${number}]: ${body}`);
          text += `[^${number}]`;
          break;
        }
        case 'office:annotation':
          text += `[comment ${this.annotation(child)}]`;
          break;
        case 'draw:frame':
        case 'draw:custom-shape':
        case 'draw:g':
          extras.push(...this.blocks(child));
          break;
        case 'text:bookmark-ref':
        case 'text:span':
        case 'text:a':
        case 'text:ruby':
        case 'text:ruby-base':
        case 'text:meta':
        case 'text:sequence':
        case 'text:date':
        case 'text:time':
        case 'text:page-number':
        case 'text:chapter':
        case 'text:title':
        case 'text:subject':
        case 'text:author-name':
          text += this.inline(child, extras);
          break;
        default:
          break;
      }
    }
    return text;
  }

  annotation(node) {
    const number = this.comments.length + 1;
    const author = ownText(find(node, 'dc:creator') ?? { children: [] });
    const body = findAll(node, 'text:p').map((p) => this.inline(p)).join(' ').replace(/\s+/g, ' ').trim();
    this.comments.push(`[comment ${number}]${author ? ' ' + author + ':' : ''} ${body}`);
    return number;
  }

  picture(node) {
    const href = String(node.attrs['xlink:href'] ?? '');
    // Only pictures stored in the file; links to other places are never followed.
    if (!href || /^[a-z][a-z0-9+.-]*:/i.test(href) || href.startsWith('/') || href.includes('..')) return;
    const name = href.replace(/^\.\//, '');
    const entry = this.zip.get(name);
    if (!entry) return;
    this.pictures.push({
      key: name,
      size: entry.size,
      label: this.label,
      load: () => this.zip.read(name, 20 * 1024 * 1024),
    });
  }
}
