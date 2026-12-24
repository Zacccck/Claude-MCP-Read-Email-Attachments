// Builds .doc, .ppt and .msg files by hand on top of the CFB library, for tests.
import CFB from 'cfb';
import { makePng } from './office-build.js';

function writeCfb(streams) {
  const container = CFB.utils.cfb_new();
  for (const [path, content] of Object.entries(streams)) CFB.utils.cfb_add(container, path, content);
  // cfb_new adds a placeholder stream that real files do not have.
  CFB.utils.cfb_del(container, '/\u0001Sh33tJ5');
  return Buffer.from(CFB.write(container, { type: 'buffer', fileType: 'cfb' }));
}

// ---------------------------------------------------------------- .doc

/**
 * A Word 97 document: one Unicode text piece. Character 13 ends a paragraph,
 * character 7 ends a table cell and, twice, a table row.
 */
export function buildDoc({ encrypted = false } = {}) {
  const body =
    'Example Corp Memo\r' +
    'Please read the \x13 HYPERLINK "https://example.com" \x14policy page\x15 before Friday.\r' +
    'Name\x07Office\x07\x07' +
    'Alice\x07Boston\x07\x07' +
    'Bob\x07Denver\x07\x07' +
    'End of memo.\r';
  const footnote = 'Footnote: dates are local.\r';
  const comment = 'Check the office list.\r';
  const textbox = 'Box: visitors sign in.\r';
  const text = body + footnote + comment + textbox;

  const fib = Buffer.alloc(0x400);
  fib.writeUInt16LE(0xa5ec, 0x00);
  fib.writeUInt16LE(0x00c1, 0x02);
  fib.writeUInt16LE(0x0200 | (encrypted ? 0x0100 : 0), 0x0a); // fWhichTblStm = 1Table
  fib.writeUInt16LE(0x00bf, 0x0c);
  fib.writeUInt16LE(14, 0x20);
  fib.writeUInt16LE(22, 0x3e);
  fib.writeUInt32LE(0x400 + text.length * 2, 0x40);
  fib.writeUInt32LE(body.length, 0x4c);
  fib.writeUInt32LE(footnote.length, 0x50);
  fib.writeUInt32LE(comment.length, 0x5c);
  fib.writeUInt32LE(textbox.length, 0x64);
  fib.writeUInt16LE(0x5d, 0x98);
  fib.writeUInt32LE(0x400, 0x18);

  // Piece table: one piece covering all text, stored as UTF-16 at offset 0x400.
  const plcPcd = Buffer.alloc(4 * 2 + 8);
  plcPcd.writeUInt32LE(0, 0);
  plcPcd.writeUInt32LE(text.length, 4);
  plcPcd.writeUInt32LE(0x400, 8 + 2);
  const clx = Buffer.concat([Buffer.from([0x02]), u32(plcPcd.length), plcPcd]);
  fib.writeUInt32LE(0, 0x01a2);
  fib.writeUInt32LE(clx.length, 0x01a6);

  const wordDocument = Buffer.concat([fib, Buffer.from(text, 'utf16le')]);
  return writeCfb({ '/WordDocument': wordDocument, '/1Table': clx });
}

function u32(value) {
  const buffer = Buffer.alloc(4);
  buffer.writeUInt32LE(value >>> 0);
  return buffer;
}

// ---------------------------------------------------------------- .ppt

function record(type, data, { instance = 0, version = 0 } = {}) {
  const header = Buffer.alloc(8);
  header.writeUInt16LE((instance << 4) | version, 0);
  header.writeUInt16LE(type, 2);
  header.writeUInt32LE(data.length, 4);
  return Buffer.concat([header, data]);
}
const container = (type, children, instance = 0) => record(type, Buffer.concat(children), { instance, version: 0xf });
const textHeader = (kind) => record(0x0f9f, u32(kind));
const chars = (text) => record(0x0fa0, Buffer.from(text, 'utf16le'));
const bytes8 = (text) => record(0x0fa8, Buffer.from(text, 'latin1'));

function persistAtom(persistId, id) {
  const data = Buffer.alloc(20);
  data.writeUInt32LE(persistId, 0);
  data.writeUInt32LE(id, 12);
  return record(0x03f3, data);
}

function drawingWithText(textRecords) {
  return container(0x040c, [
    container(0xf002, [container(0xf003, [container(0xf004, [container(0xf00d, textRecords)])])]),
  ]);
}

function slideContainer({ notesId = 0, hidden = false, shapeText }) {
  const slideAtom = Buffer.alloc(24);
  slideAtom.writeUInt32LE(notesId, 16);
  const info = Buffer.alloc(16);
  info.writeUInt16LE(hidden ? 0x4 : 0, 10);
  return container(0x03ee, [
    record(0x03ef, slideAtom, { version: 2 }),
    record(0x03f9, info),
    drawingWithText([textHeader(4), bytes8(shapeText)]),
  ]);
}

/**
 * Two slides. The second slide is stored first in the stream, so order must come
 * from the slide list. Slide 2 is hidden. Slide 1 has speaker notes.
 */
export function buildPpt({ encrypted = false } = {}) {
  const slide1 = slideContainer({ notesId: 0x100, shapeText: 'Text box: Example Corp' });
  const slide2 = slideContainer({ hidden: true, shapeText: 'Contact alice@example.com' });
  const notes = container(0x03f0, [drawingWithText([textHeader(2), chars('Remember to thank the team.')])]);

  const slideList = container(
    0x0ff0,
    [
      persistAtom(2, 256),
      textHeader(0),
      chars('Quarterly review'),
      textHeader(1),
      chars('Revenue up\rCosts flat'),
      persistAtom(3, 257),
      textHeader(0),
      chars('Appendix'),
    ],
    0
  );
  const notesList = container(0x0ff0, [persistAtom(4, 0x100)], 2);
  const documentContainer = container(0x03e8, [record(0x03e9, Buffer.alloc(40), { version: 1 }), slideList, notesList]);

  const parts = [];
  let offset = 0;
  const offsets = {};
  const place = (key, buffer) => {
    offsets[key] = offset;
    parts.push(buffer);
    offset += buffer.length;
  };
  place('doc', documentContainer);
  place(3, slide2);
  place(2, slide1);
  place(4, notes);

  const persistData = Buffer.concat([u32(1 | (4 << 20)), u32(offsets.doc), u32(offsets[2]), u32(offsets[3]), u32(offsets[4])]);
  place('persist', record(0x1772, persistData));
  const edit = Buffer.alloc(28);
  edit.writeUInt32LE(0, 8); // no older edit
  edit.writeUInt32LE(offsets.persist, 12);
  edit.writeUInt32LE(1, 16); // document persist id
  place('edit', record(0x0ff5, edit));
  const stream = Buffer.concat(parts);

  const currentUser = Buffer.alloc(20 + 8);
  currentUser.writeUInt32LE(20, 0);
  currentUser.writeUInt32LE(encrypted ? 0xf3d1c4df : 0xe391c05f, 4);
  currentUser.writeUInt32LE(offsets.edit, 8);
  const userAtom = record(0x0ff6, currentUser);

  const png = makePng(180, 140, 5);
  const blip = record(0xf01e, Buffer.concat([Buffer.alloc(16, 1), Buffer.from([0xff]), png]), { instance: 0x6e0 });
  return writeCfb({ '/PowerPoint Document': stream, '/Current User': userAtom, '/Pictures': blip });
}

// ---------------------------------------------------------------- .msg

const PT_STRING = 0x001f;
const PT_LONG = 0x0003;
const PT_BINARY = 0x0102;
const PT_TIME = 0x0040;
const PT_OBJECT = 0x000d;

function propStreamName(id, type) {
  return `__substg1.0_${id.toString(16).toUpperCase().padStart(4, '0')}${type.toString(16).toUpperCase().padStart(4, '0')}`;
}

/** The fixed-size property stream: header, then 16 bytes per property. */
function propertyStream(headerSize, fixed, variable) {
  const header = Buffer.alloc(headerSize);
  const entries = [];
  for (const [id, type, value] of fixed) {
    const entry = Buffer.alloc(16);
    entry.writeUInt32LE(((id << 16) | type) >>> 0, 0);
    entry.writeUInt32LE(6, 4);
    if (type === PT_TIME) entry.writeBigUInt64LE(value, 8);
    else entry.writeUInt32LE(value, 8);
    entries.push(entry);
  }
  for (const [id, type, length] of variable) {
    const entry = Buffer.alloc(16);
    entry.writeUInt32LE(((id << 16) | type) >>> 0, 0);
    entry.writeUInt32LE(6, 4);
    entry.writeUInt32LE(length, 8);
    entries.push(entry);
  }
  return { header, body: Buffer.concat(entries) };
}

function fileTime(iso) {
  return BigInt(Date.parse(iso)) * 10000n + 116444736000000000n;
}

/**
 * @param {object} message
 * @param {string} message.subject
 * @param {string} [message.body]
 * @param {string} [message.html]
 * @param {Array<[string, string, 'to'|'cc']>} message.recipients name, address, kind
 * @param {Array<{ name: string, data?: Buffer, message?: object }>} [message.attachments]
 */
export function buildMsg(message) {
  return writeCfb(msgStreams(message, '', true));
}

function msgStreams(message, prefix, topLevel) {
  const streams = {};
  const variable = [];
  const addString = (id, value) => {
    if (value === undefined) return;
    const data = Buffer.from(value + '\0', 'utf16le');
    streams[`${prefix}/${propStreamName(id, PT_STRING)}`] = data;
    variable.push([id, PT_STRING, data.length]);
  };
  const addBinary = (id, data) => {
    streams[`${prefix}/${propStreamName(id, PT_BINARY)}`] = data;
    variable.push([id, PT_BINARY, data.length]);
  };
  addString(0x001a, 'IPM.Note');
  addString(0x0037, message.subject);
  addString(0x0c1a, message.senderName ?? 'Alice Example');
  addString(0x0c1f, message.senderEmail ?? 'alice@example.com');
  addString(0x5d01, message.senderEmail ?? 'alice@example.com');
  addString(0x0065, message.senderEmail ?? 'alice@example.com');
  addString(0x1000, message.body);
  if (message.html) addBinary(0x1013, Buffer.from(message.html, 'utf8'));

  const recipients = message.recipients ?? [];
  recipients.forEach(([name, address, kind], index) => {
    const dir = `${prefix}/__recip_version1.0_#${index.toString(16).toUpperCase().padStart(8, '0')}`;
    const recipVariable = [];
    for (const [id, value] of [[0x3001, name], [0x3003, address], [0x39fe, address]]) {
      const data = Buffer.from(value + '\0', 'utf16le');
      streams[`${dir}/${propStreamName(id, PT_STRING)}`] = data;
      recipVariable.push([id, PT_STRING, data.length]);
    }
    const props = propertyStream(8, [[0x0c15, PT_LONG, kind === 'cc' ? 2 : 1]], recipVariable);
    streams[`${dir}/__properties_version1.0`] = Buffer.concat([props.header, props.body]);
  });

  const attachments = message.attachments ?? [];
  attachments.forEach((attachment, index) => {
    const dir = `${prefix}/__attach_version1.0_#${index.toString(16).toUpperCase().padStart(8, '0')}`;
    const attachVariable = [];
    const name = Buffer.from(attachment.name + '\0', 'utf16le');
    streams[`${dir}/${propStreamName(0x3707, PT_STRING)}`] = name;
    streams[`${dir}/${propStreamName(0x3001, PT_STRING)}`] = name;
    attachVariable.push([0x3707, PT_STRING, name.length], [0x3001, PT_STRING, name.length]);
    let method = 1;
    if (attachment.message) {
      method = 5;
      Object.assign(streams, msgStreams(attachment.message, `${dir}/${propStreamName(0x3701, PT_OBJECT)}`, false));
    } else {
      streams[`${dir}/${propStreamName(0x3701, PT_BINARY)}`] = attachment.data;
      attachVariable.push([0x3701, PT_BINARY, attachment.data.length]);
    }
    const props = propertyStream(8, [[0x3705, PT_LONG, method], [0x0e20, PT_LONG, attachment.data?.length ?? 0]], attachVariable);
    streams[`${dir}/__properties_version1.0`] = Buffer.concat([props.header, props.body]);
  });

  const props = propertyStream(topLevel ? 32 : 24, [[0x0e06, PT_TIME, fileTime(message.date ?? '2026-03-02T09:30:00Z')]], variable);
  props.header.writeUInt32LE(recipients.length, 8);
  props.header.writeUInt32LE(attachments.length, 12);
  props.header.writeUInt32LE(recipients.length, 16);
  props.header.writeUInt32LE(attachments.length, 20);
  streams[`${prefix}/__properties_version1.0`] = Buffer.concat([props.header, props.body]);
  if (topLevel) streams['/__nameid_version1.0/__substg1.0_00020102'] = Buffer.alloc(0);
  return streams;
}
