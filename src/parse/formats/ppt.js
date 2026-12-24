import CFB from 'cfb';
import { compactText, parseRanges, formatCount } from '../text-util.js';
import { sendPictures } from '../media.js';
import { ParseError } from '../errors.js';

// PowerPoint 97-2003 (.ppt): a record walker over the "PowerPoint Document" stream
// (MS-PPT). Slides come in presentation order from the persist directory and the
// slide list; text comes from the outline text of each slide and from its shapes.

const DAMAGED = 'This presentation seems to be damaged and could not be opened.';

const RT = {
  document: 0x03e8,
  slide: 0x03ee,
  slideAtom: 0x03ef,
  notes: 0x03f0,
  slidePersistAtom: 0x03f3,
  slideShowSlideInfoAtom: 0x03f9,
  slideListWithText: 0x0ff0,
  userEditAtom: 0x0ff5,
  currentUserAtom: 0x0ff6,
  textHeaderAtom: 0x0f9f,
  textCharsAtom: 0x0fa0,
  textBytesAtom: 0x0fa8,
  persistDirectoryAtom: 0x1772,
};

const TITLE_TYPES = new Set([0, 6]);
const NOTES_TYPE = 2;
const MAX_DEPTH = 40;

/** Child records of a container, between start and end. Stops at a broken header. */
function* records(buffer, start, end) {
  let at = start;
  while (at + 8 <= end) {
    const verInstance = buffer.readUInt16LE(at);
    const type = buffer.readUInt16LE(at + 2);
    const length = buffer.readUInt32LE(at + 4);
    const bodyStart = at + 8;
    const bodyEnd = bodyStart + length;
    if (bodyEnd > end) return;
    yield { version: verInstance & 0xf, instance: verInstance >> 4, type, start: bodyStart, end: bodyEnd, offset: at };
    at = bodyEnd;
  }
}

function recordAt(buffer, offset) {
  if (!Number.isInteger(offset) || offset < 0 || offset + 8 > buffer.length) return null;
  const next = records(buffer, offset, buffer.length).next();
  return next.done ? null : next.value;
}

function cleanText(text) {
  return text.replace(/[\r\x0b]/g, '\n').replace(/[\x00-\x08\x0e-\x1f]/g, '').trim();
}

/** Text atoms anywhere below a record, with the text type of the header before each. */
function collectTexts(buffer, record, ctx) {
  const texts = [];
  const stack = [{ record, depth: 0 }];
  let lastType = -1;
  let steps = 0;
  while (stack.length) {
    const { record: current, depth } = stack.pop();
    if ((++steps & 0xfff) === 0) ctx.checkTime();
    const children = [...records(buffer, current.start, current.end)];
    for (let index = children.length - 1; index >= 0; index -= 1) {
      const child = children[index];
      if (child.version === 0xf && depth < MAX_DEPTH) stack.push({ record: child, depth: depth + 1 });
    }
    for (const child of children) {
      if (child.type === RT.textHeaderAtom && child.end - child.start >= 4) lastType = buffer.readUInt32LE(child.start);
      else if (child.type === RT.textCharsAtom) texts.push({ type: lastType, text: cleanText(buffer.toString('utf16le', child.start, child.end)) });
      else if (child.type === RT.textBytesAtom) texts.push({ type: lastType, text: cleanText(buffer.toString('latin1', child.start, child.end)) });
    }
  }
  return texts.filter((item) => item.text);
}

function readPersistDirectory(buffer, currentEdit) {
  const directory = new Map();
  let documentRef = null;
  const visited = new Set();
  let offset = currentEdit;
  for (let guard = 0; guard < 1000 && offset > 0 && !visited.has(offset); guard += 1) {
    visited.add(offset);
    const edit = recordAt(buffer, offset);
    if (!edit || edit.type !== RT.userEditAtom || edit.end - edit.start < 20) break;
    const lastEdit = buffer.readUInt32LE(edit.start + 8);
    const persistOffset = buffer.readUInt32LE(edit.start + 12);
    if (documentRef === null) documentRef = buffer.readUInt32LE(edit.start + 16);
    const persist = recordAt(buffer, persistOffset);
    if (persist && persist.type === RT.persistDirectoryAtom) {
      let at = persist.start;
      while (at + 4 <= persist.end) {
        const header = buffer.readUInt32LE(at);
        const firstId = header & 0xfffff;
        const count = header >>> 20;
        at += 4;
        for (let index = 0; index < count && at + 4 <= persist.end; index += 1, at += 4) {
          const id = firstId + index;
          if (!directory.has(id)) directory.set(id, buffer.readUInt32LE(at));
        }
      }
    }
    offset = lastEdit;
  }
  return { directory, documentRef };
}

export async function parse(input, ctx) {
  let container;
  try {
    container = CFB.read(input.bytes, { type: 'buffer' });
  } catch {
    throw new ParseError('corrupt', DAMAGED);
  }
  const streamOf = (name) => {
    const entry = CFB.find(container, name);
    return entry?.content ? Buffer.from(entry.content) : null;
  };
  const stream = streamOf('PowerPoint Document');
  if (!stream) throw new ParseError('corrupt', DAMAGED);

  let currentEdit = -1;
  const currentUser = streamOf('Current User');
  if (currentUser && currentUser.length >= 20) {
    const token = currentUser.readUInt32LE(12);
    if (token === 0xf3d1c4df) {
      throw new ParseError('encrypted', 'This presentation is protected with a password and cannot be opened.');
    }
    currentEdit = currentUser.readUInt32LE(16);
  }

  const slides = findSlides(stream, currentEdit, ctx);
  const selection = parseRanges(ctx.options.pages, slides.length);
  const numbers = selection ?? slides.map((_, index) => index + 1);

  const out = [];
  const hidden = [];
  for (const number of numbers) {
    ctx.checkTime();
    const slide = slides[number - 1];
    const texts = [...slide.outline];
    const seen = new Set(texts.map((item) => item.text));
    for (const item of slide.shapes) {
      if (!seen.has(item.text)) {
        seen.add(item.text);
        texts.push(item);
      }
    }
    const titleIndex = texts.findIndex((item) => TITLE_TYPES.has(item.type));
    const title = titleIndex >= 0 ? texts.splice(titleIndex, 1)[0].text.replace(/\s+/g, ' ') : '';
    if (slide.hidden) hidden.push(number);
    const parts = [`## Slide ${number}${slide.hidden ? ' (hidden)' : ''}${title ? ': ' + title : ''}`];
    parts.push(...texts.map((item) => item.text));
    if (slide.notes) parts.push('Notes: ' + slide.notes);
    out.push(parts.join('\n\n'));
  }

  await sendPictures(ctx, pictures(streamOf('Pictures')));
  if (selection) ctx.note(`Showing ${formatCount(numbers.length)} of ${formatCount(slides.length)} slides.`);
  if (hidden.length) ctx.note('Some slides are hidden in the presentation; they are marked "(hidden)".');
  return {
    kind: 'ppt',
    text: compactText(out.join('\n\n')) || '(This presentation has no text.)',
    meta: { slides: slides.length, shownSlides: numbers, hiddenSlides: hidden },
  };
}

function findSlides(stream, currentEdit, ctx) {
  const { directory, documentRef } = currentEdit >= 0 ? readPersistDirectory(stream, currentEdit) : { directory: new Map() };
  const documentRecord = documentRef !== null && directory.has(documentRef) ? recordAt(stream, directory.get(documentRef)) : null;

  const slides = [];
  const notesPersist = new Map();
  if (documentRecord?.type === RT.document) {
    for (const list of records(stream, documentRecord.start, documentRecord.end)) {
      if (list.type !== RT.slideListWithText) continue;
      if (list.instance === 2) {
        // Notes: their id (used by the slide) to their persist reference.
        for (const child of records(stream, list.start, list.end)) {
          if (child.type === RT.slidePersistAtom && child.end - child.start >= 16) {
            notesPersist.set(stream.readUInt32LE(child.start + 12), stream.readUInt32LE(child.start));
          }
        }
        continue;
      }
      if (list.instance !== 0) continue;
      let current = null;
      let lastType = -1;
      for (const child of records(stream, list.start, list.end)) {
        if (child.type === RT.slidePersistAtom && child.end - child.start >= 4) {
          current = { persistRef: stream.readUInt32LE(child.start), outline: [], shapes: [], hidden: false, notes: '' };
          slides.push(current);
        } else if (!current) {
          continue;
        } else if (child.type === RT.textHeaderAtom && child.end - child.start >= 4) {
          lastType = stream.readUInt32LE(child.start);
        } else if (child.type === RT.textCharsAtom || child.type === RT.textBytesAtom) {
          const text = cleanText(stream.toString(child.type === RT.textCharsAtom ? 'utf16le' : 'latin1', child.start, child.end));
          if (text) current.outline.push({ type: lastType, text });
        }
      }
    }
    for (const slide of slides) {
      const record = recordAt(stream, directory.get(slide.persistRef));
      if (record?.type === RT.slide) fillSlide(stream, record, slide, directory, notesPersist, ctx);
    }
  }

  if (!slides.length) {
    // No usable directory: take slide containers in the order they are stored.
    for (const record of records(stream, 0, stream.length)) {
      ctx.checkTime();
      if (record.type !== RT.slide) continue;
      const slide = { outline: [], shapes: [], hidden: false, notes: '' };
      fillSlide(stream, record, slide, directory, new Map(), ctx);
      slides.push(slide);
    }
  }
  if (!slides.length) throw new ParseError('corrupt', DAMAGED);
  return slides;
}

function fillSlide(stream, record, slide, directory, notesPersist, ctx) {
  for (const child of records(stream, record.start, record.end)) {
    if (child.type === RT.slideShowSlideInfoAtom && child.end - child.start >= 12) {
      slide.hidden = (stream.readUInt16LE(child.start + 10) & 0x4) !== 0;
    } else if (child.type === RT.slideAtom && child.end - child.start >= 20) {
      const notesId = stream.readUInt32LE(child.start + 16);
      const persistRef = notesId ? notesPersist.get(notesId) : undefined;
      const notes = persistRef !== undefined && directory.has(persistRef) ? recordAt(stream, directory.get(persistRef)) : null;
      if (notes?.type === RT.notes) {
        const texts = collectTexts(stream, notes, ctx);
        const body = texts.filter((item) => item.type === NOTES_TYPE);
        slide.notes = (body.length ? body : texts).map((item) => item.text).join('\n');
      }
    }
  }
  slide.shapes = collectTexts(stream, { start: record.start, end: record.end }, ctx).filter(
    (item) => !/^\*$/.test(item.text)
  );
}

/** PNG and JPEG pictures stored as blips in the "Pictures" stream. */
function pictures(stream) {
  if (!stream) return [];
  const found = [];
  for (const record of records(stream, 0, stream.length)) {
    let skip = -1;
    if (record.type === 0xf01e) skip = record.instance === 0x6e1 ? 33 : 17; // PNG
    else if (record.type === 0xf01d) skip = record.instance === 0x46b || record.instance === 0x6e3 ? 33 : 17; // JPEG
    if (skip < 0 || record.end - record.start <= skip) continue;
    found.push({
      key: `${record.offset}`,
      size: record.end - record.start - skip,
      label: `Picture ${found.length + 1}`,
      bytes: stream.subarray(record.start + skip, record.end),
    });
    if (found.length >= 200) break;
  }
  return found;
}
