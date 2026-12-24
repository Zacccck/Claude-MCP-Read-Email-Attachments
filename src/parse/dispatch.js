import { createContext } from './context.js';
import { detectType } from './detect.js';
import { ParseError } from './errors.js';
import { LIMITS } from './limits.js';

// type -> loader. Parsers are loaded on demand: most jobs need one of them. The names
// are written out, so that the tool that packs the extension can follow them.
const PARSERS = {
  pdf: () => import('./formats/pdf.js'),
  image: () => import('./formats/image.js'),
  docx: () => import('./formats/docx.js'),
  odt: () => import('./formats/odf.js'),
  odp: () => import('./formats/odf.js'),
  pptx: () => import('./formats/pptx.js'),
  sheet: () => import('./formats/sheet.js'),
  doc: () => import('./formats/doc.js'),
  ppt: () => import('./formats/ppt.js'),
  eml: () => import('./formats/eml.js'),
  msg: () => import('./formats/msg.js'),
  zip: () => import('./formats/archive.js'),
  archive: () => import('./formats/archive.js'),
  rtf: () => import('./formats/rtf.js'),
  html: () => import('./formats/text.js'),
  text: () => import('./formats/text.js'),
};

/** Parses one file, at any depth. */
export async function parseInput(input, ctx) {
  ctx.checkTime();
  if (!input.bytes?.length) {
    return { kind: 'empty', text: '(This file is empty.)', meta: {} };
  }
  const type = detectType(input);
  const load = PARSERS[type];
  if (!load) {
    if (type === 'encrypted-office') {
      throw new ParseError('encrypted', 'This Office file is protected with a password and cannot be opened.');
    }
    throw new ParseError('unsupported', 'This type of file cannot be read.');
  }
  if (input.select?.length && !['zip', 'archive', 'eml', 'msg'].includes(type)) {
    throw new ParseError('not_found', 'There is no file at that path inside this attachment.');
  }
  const { parse } = await load();
  const part = await parse({ ...input, type }, ctx);
  if (part.text.length > ctx.limits.maxTextChars) {
    part.text = part.text.slice(0, ctx.limits.maxTextChars);
    ctx.note('The text of this file is extremely long; only the first part was kept.');
  }
  return part;
}

/** Entry point used by the reading thread. `path` uses '!/' between container levels. */
export async function parseAttachment({ bytes, filename, contentType, options = {}, limits = LIMITS }) {
  const buffer = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (buffer.length > limits.maxInputBytes) {
    throw new ParseError('too_large', 'This attachment is larger than this extension is willing to open.');
  }
  const { prepareImage } = await import('./formats/image.js');
  const { path = '', ...rest } = options;
  const ctx = createContext({ limits, options: rest, prepareImage, parseInput });
  const part = await parseInput(
    {
      bytes: buffer,
      filename: filename || 'attachment',
      contentType: contentType || '',
      path: '',
      select: path ? path.split('!/') : [],
      depth: 0,
    },
    ctx
  );
  return { kind: part.kind, text: part.text, meta: part.meta ?? {}, notes: ctx.notes, images: ctx.images, faults: ctx.faults };
}
