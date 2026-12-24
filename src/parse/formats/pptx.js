import { OfficePackage } from '../ooxml.js';
import { kid, kids, elements, find, findAll, ownText, path } from '../xml.js';
import { chartToText } from '../charts.js';
import { compactText, markdownTable, parseRanges, formatCount } from '../text-util.js';
import { sendPictures } from '../media.js';
import { ParseError } from '../errors.js';

// PowerPoint (.pptx, .ppsx, .pptm): slides in presentation order, title first, then
// the other shapes in reading order, tables, charts with their values, SmartArt
// text and speaker notes.

const skip = (name) => name === 'a:rPr' || name === 'a:endParaRPr' || name === 'p:extLst';
const TITLE_TYPES = new Set(['title', 'ctrTitle']);
const BODY_TYPES = new Set(['body', 'subTitle', 'obj', undefined]);

export async function parse(input, ctx) {
  const pkg = new OfficePackage(input.bytes, ctx);
  const main = pkg.mainPart('ppt/presentation.xml');
  const presentation = pkg.xml(main, { skip });
  if (!presentation) throw new ParseError('corrupt', 'This file seems to be damaged and could not be opened.');

  const rels = pkg.rels(main);
  const slides = [];
  for (const sldId of kids(kid(presentation, 'p:sldIdLst'), 'p:sldId')) {
    const target = rels.get(sldId.attrs['r:id'])?.target;
    if (target && pkg.has(target)) slides.push(target);
  }

  const selection = parseRanges(ctx.options.pages, slides.length);
  const numbers = selection ?? slides.map((_, index) => index + 1);
  if (selection && !selection.length) {
    throw new ParseError('bad_request', `This presentation has ${slides.length} slides; the selection matches none of them.`);
  }

  const out = [];
  const pictures = [];
  const hidden = [];
  let chartCount = 0;
  for (const number of numbers) {
    ctx.checkTime();
    const part = slides[number - 1];
    let slide;
    try {
      slide = pkg.xml(part, { skip });
    } catch (error) {
      if (error instanceof ParseError && error.code === 'corrupt') {
        out.push(`## Slide ${number}\n(This slide could not be read.)`);
        continue;
      }
      throw error;
    }
    const reader = new SlideReader(pkg, ctx, part, number, () => ++chartCount);
    const isHidden = slide.attrs.show === '0' || slide.attrs.show === 'false';
    if (isHidden) hidden.push(number);
    const items = reader.readTree(path(slide, 'p:cSld', 'p:spTree'), { x: 0, y: 0 });
    const titleItem = items.find((item) => item.title && item.text);
    const rest = items.filter((item) => item !== titleItem && item.text);
    rest.sort((a, b) => a.y - b.y || a.x - b.x || a.order - b.order);

    const heading = `## Slide ${number}${isHidden ? ' (hidden)' : ''}${titleItem ? ': ' + titleItem.text.replace(/\s+/g, ' ') : ''}`;
    const parts = [heading, ...rest.map((item) => item.text)];
    const notes = reader.readNotes();
    if (notes) parts.push('Notes: ' + notes);
    out.push(parts.join('\n\n'));
    pictures.push(...reader.pictures);
  }

  await sendPictures(ctx, pictures);
  if (selection) ctx.note(`Showing ${formatCount(numbers.length)} of ${formatCount(slides.length)} slides.`);
  if (hidden.length) ctx.note('Some slides are hidden in the presentation; they are marked "(hidden)".');
  return {
    kind: 'pptx',
    text: compactText(out.join('\n\n')) || '(This presentation has no text.)',
    meta: { slides: slides.length, shownSlides: numbers, hiddenSlides: hidden, charts: chartCount },
  };
}

class SlideReader {
  constructor(pkg, ctx, part, number, nextChart) {
    this.pkg = pkg;
    this.ctx = ctx;
    this.part = part;
    this.number = number;
    this.nextChart = nextChart;
    this.rels = pkg.rels(part);
    this.pictures = [];
    this.order = 0;
  }

  position(node, offset) {
    const xfrm = find(node, ['a:xfrm', 'p:xfrm'], (element) => element.name === 'p:txBody');
    const off = kid(xfrm, 'a:off');
    if (!off) return null;
    return { x: offset.x + Number(off.attrs.x || 0), y: offset.y + Number(off.attrs.y || 0) };
  }

  readTree(tree, offset, depth = 0) {
    const items = [];
    if (!tree || depth > 30) return items;
    for (const node of elements(tree)) {
      this.ctx.checkTime();
      if (node.name === 'mc:AlternateContent') {
        items.push(...this.readTree(kid(node, 'mc:Choice') ?? kid(node, 'mc:Fallback'), offset, depth + 1));
        continue;
      }
      if (node.name === 'p:grpSp') {
        const at = this.position(kid(node, 'p:grpSpPr') ?? node, offset) ?? offset;
        const inner = this.readTree(node, at, depth + 1);
        // A group reads as one block in the place of the group.
        inner.sort((a, b) => a.y - b.y || a.x - b.x || a.order - b.order);
        const text = inner.map((item) => item.text).filter(Boolean).join('\n');
        if (text) items.push({ text, x: at.x, y: at.y, order: this.order++ });
        continue;
      }
      const item = this.readShape(node, offset);
      if (item) items.push(item);
    }
    return items;
  }

  readShape(node, offset) {
    const ph = find(node, 'p:ph', (element) => element.name === 'p:txBody' || element.name === 'a:graphic');
    const phType = ph?.attrs.type;
    const at = this.position(node, offset);
    const title = Boolean(ph && TITLE_TYPES.has(phType));
    const base = {
      title,
      x: at?.x ?? 0,
      y: title ? -1 : at?.y ?? 0,
      order: this.order++,
    };

    if (node.name === 'p:sp' || node.name === 'p:cxnSp') {
      const bulleted = Boolean(ph && BODY_TYPES.has(phType)) && !title;
      const text = textBody(kid(node, 'p:txBody'), bulleted);
      this.collectPictures(node, '');
      return text ? { ...base, text } : null;
    }
    if (node.name === 'p:pic') {
      this.collectPictures(node, find(node, 'p:cNvPr')?.attrs.descr ?? '');
      return null;
    }
    if (node.name === 'p:graphicFrame') {
      const data = find(node, 'a:graphicData');
      const table = kid(data, 'a:tbl');
      if (table) return { ...base, text: tableText(table) };
      const chart = kid(data, 'c:chart') ?? find(data, 'cx:chart');
      if (chart) {
        const target = this.rels.get(chart.attrs['r:id'])?.target;
        const root = target ? this.safeXml(target) : null;
        if (root) return { ...base, text: chartToText(root, `Chart ${this.nextChart()}`) };
        return null;
      }
      const diagram = kid(data, 'dgm:relIds');
      if (diagram) {
        const target = this.rels.get(diagram.attrs['r:dm'])?.target;
        const root = target ? this.safeXml(target) : null;
        const text = root ? smartArtText(root) : '';
        return text ? { ...base, text } : null;
      }
    }
    return null;
  }

  collectPictures(node, alt) {
    for (const blip of findAll(node, 'a:blip')) {
      const target = this.rels.get(blip.attrs['r:embed'])?.target;
      const picture = target ? this.pkg.picture(target, `Slide ${this.number}${alt ? ': ' + alt : ''}`) : null;
      if (picture) this.pictures.push(picture);
    }
  }

  safeXml(target) {
    try {
      return this.pkg.xml(target, { skip });
    } catch (error) {
      if (error instanceof ParseError && error.code === 'corrupt') return null;
      throw error;
    }
  }

  readNotes() {
    const target = [...this.rels.values()].find((rel) => rel.type === 'notesSlide')?.target;
    const notes = target ? this.safeXml(target) : null;
    if (!notes) return '';
    const texts = [];
    for (const shape of findAll(path(notes, 'p:cSld', 'p:spTree'), 'p:sp')) {
      const ph = find(shape, 'p:ph');
      // A placeholder without a type is "obj", which on a notes page is the notes text.
      if (!ph || !['body', 'obj', undefined].includes(ph.attrs.type)) continue;
      const text = textBody(kid(shape, 'p:txBody'), false);
      if (text) texts.push(text);
    }
    return texts.join('\n');
  }
}

/** Paragraphs of a text body (a:txBody or p:txBody). */
export function textBody(body, bulleted) {
  if (!body) return '';
  const lines = [];
  for (const paragraph of kids(body, 'a:p')) {
    let text = '';
    for (const run of elements(paragraph)) {
      if (run.name === 'a:r' || run.name === 'a:fld') text += ownText(kid(run, 'a:t'));
      else if (run.name === 'a:br') text += '\n';
      else if (run.name === 'mc:AlternateContent') text += findAll(run, 'a:t').map(ownText).join('');
    }
    text = text.trim();
    if (!text) continue;
    const pPr = kid(paragraph, 'a:pPr');
    const level = Math.min(Number(pPr?.attrs.lvl ?? 0) || 0, 8);
    const noBullet = Boolean(kid(pPr, 'a:buNone'));
    const hasBullet = Boolean(kid(pPr, 'a:buChar') || kid(pPr, 'a:buAutoNum'));
    if ((bulleted && !noBullet) || hasBullet) text = '  '.repeat(level) + '- ' + text;
    lines.push(text);
  }
  return lines.join('\n');
}

function tableText(table) {
  const rows = [];
  for (const row of kids(table, 'a:tr')) {
    const cells = [];
    for (const cell of kids(row, 'a:tc')) {
      const merged = cell.attrs.hMerge === '1' || cell.attrs.vMerge === '1';
      cells.push(merged ? '' : textBody(kid(cell, 'a:txBody'), false));
    }
    rows.push(cells);
  }
  return markdownTable(rows);
}

/** SmartArt: the text of its nodes from the data part, as an indented list. */
export function smartArtText(data) {
  const points = new Map();
  let docId = null;
  for (const pt of findAll(data, 'dgm:pt')) {
    const type = pt.attrs.type ?? 'node';
    if (type === 'doc') docId = pt.attrs.modelId;
    if (type !== 'node' && type !== 'doc') continue;
    const text = kids(kid(pt, 'dgm:t'), 'a:p')
      .map((paragraph) => findAll(paragraph, 'a:t').map(ownText).join(''))
      .filter((line) => line.trim())
      .join(' ');
    points.set(pt.attrs.modelId, { type, text, children: [] });
  }
  const connections = findAll(data, 'dgm:cxn').filter((cxn) => (cxn.attrs.type ?? 'parOf') === 'parOf');
  connections.sort((a, b) => Number(a.attrs.srcOrd ?? 0) - Number(b.attrs.srcOrd ?? 0));
  const hasParent = new Set();
  for (const cxn of connections) {
    const parent = points.get(cxn.attrs.srcId);
    if (parent && points.has(cxn.attrs.destId) && !hasParent.has(cxn.attrs.destId)) {
      parent.children.push(cxn.attrs.destId);
      hasParent.add(cxn.attrs.destId);
    }
  }
  const lines = [];
  const visited = new Set();
  const walk = (id, level) => {
    if (visited.has(id) || level > 20) return;
    visited.add(id);
    const point = points.get(id);
    if (!point) return;
    if (point.type === 'node' && point.text) lines.push('  '.repeat(Math.max(level, 0)) + '- ' + point.text);
    for (const child of point.children) walk(child, point.type === 'doc' ? level : level + 1);
  };
  if (docId) walk(docId, 0);
  for (const [id, point] of points) if (!visited.has(id) && point.type === 'node' && point.text) lines.push('- ' + point.text);
  return lines.join('\n');
}
