import { SaxesParser } from 'saxes';
import { ParseError } from './errors.js';

// A small, safe XML tree. Document type declarations are refused (Office and
// OpenDocument never use them, attacks do), so no entity is ever defined or
// followed. Element names get a fixed prefix per namespace, whatever prefix the
// file chose, so 'w:p' always means a Word paragraph.

const NAMESPACES = {
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main': 'w',
  'http://purl.oclc.org/ooxml/wordprocessingml/main': 'w',
  'http://schemas.openxmlformats.org/drawingml/2006/main': 'a',
  'http://purl.oclc.org/ooxml/drawingml/main': 'a',
  'http://schemas.openxmlformats.org/presentationml/2006/main': 'p',
  'http://purl.oclc.org/ooxml/presentationml/main': 'p',
  'http://schemas.openxmlformats.org/drawingml/2006/chart': 'c',
  'http://purl.oclc.org/ooxml/drawingml/chart': 'c',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships': 'r',
  'http://purl.oclc.org/ooxml/officeDocument/relationships': 'r',
  'http://schemas.openxmlformats.org/package/2006/relationships': 'rel',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing': 'wp',
  'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing': 'wp',
  'http://schemas.openxmlformats.org/drawingml/2006/picture': 'pic',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram': 'dgm',
  'http://schemas.openxmlformats.org/markup-compatibility/2006': 'mc',
  'http://schemas.openxmlformats.org/officeDocument/2006/math': 'm',
  'urn:schemas-microsoft-com:vml': 'v',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape': 'wps',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup': 'wpg',
  'http://schemas.microsoft.com/office/word/2015/wordml/symex': 'w16se',
  'http://schemas.microsoft.com/office/drawing/2014/chartex': 'cx',
  'http://schemas.microsoft.com/office/drawing/2008/diagram': 'dsp',
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main': 'x',
  'urn:oasis:names:tc:opendocument:xmlns:office:1.0': 'office',
  'urn:oasis:names:tc:opendocument:xmlns:text:1.0': 'text',
  'urn:oasis:names:tc:opendocument:xmlns:table:1.0': 'table',
  'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0': 'draw',
  'urn:oasis:names:tc:opendocument:xmlns:presentation:1.0': 'presentation',
  'urn:oasis:names:tc:opendocument:xmlns:style:1.0': 'style',
  'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0': 'manifest',
  'http://www.w3.org/1999/xlink': 'xlink',
  'http://purl.org/dc/elements/1.1/': 'dc',
  'http://www.w3.org/XML/1998/namespace': 'xml',
};

const MS = 'http://schemas.microsoft.com/office/';
// Additions to the format that today's Office understands. Content can be stored in several
// versions, each naming the additions it needs; Office shows the first it understands, and
// so do we. Otherwise a version made for nobody could carry a text that no person sees.
const UNDERSTOOD = new Set([
  'urn:schemas-microsoft-com:vml',
  ...['Shape', 'Group', 'Canvas', 'Ink', 'Drawing'].map((kind) => `${MS}word/2010/wordprocessing${kind}`),
  ...['word/2010/wordml', 'word/2012/wordml', 'word/2015/wordml/symex', 'powerpoint/2010/main', 'powerpoint/2012/main'].map((name) => MS + name),
  ...['slidezoom', 'sectionzoom', 'summaryzoom'].map((name) => `${MS}powerpoint/2016/${name}`),
  ...['2010/main', '2014/main', '2014/chartex', '2015/9/8/chartex', '2015/10/21/chartex', '2016/ink', '2016/SVG/main', '2017/model3d', '2017/decorative', '2007/8/2/chart'].map((name) => `${MS}drawing/${name}`),
  ...[9, 10, 11, 12, 13, 14].map((day) => `${MS}drawing/2016/5/${day}/chartex`),
]);

const DAMAGED = 'This file seems to be damaged and could not be opened.';

/**
 * @typedef {{ name: string, attrs: Record<string, string>, children: Array<XmlElement|string> }} XmlElement
 */

/** Bytes of an XML part to a string: UTF-16 with a byte-order mark, otherwise UTF-8. */
export function xmlBytesToString(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  return new TextDecoder('utf-8').decode(bytes);
}

function canonical(prefix, local, uri) {
  const known = NAMESPACES[uri];
  if (known) return known + ':' + local;
  return prefix ? prefix + ':' + local : local;
}

/**
 * @param {Buffer|string} input
 * @param {object} [options]
 * @param {(name: string) => boolean} [options.skip] subtrees to leave out, by canonical name
 * @param {number} [options.maxDepth]
 * @param {number} [options.maxNodes]
 * @param {{ checkTime(): void, takeXmlWork(count: number): void }} [options.ctx]
 * @returns {XmlElement}
 */
export function parseXml(input, { skip, maxDepth = 160, maxNodes = 3_000_000, ctx } = {}) {
  const text = typeof input === 'string' ? input : xmlBytesToString(input);
  const parser = new SaxesParser({ xmlns: true, position: false });
  const root = { name: '#root', attrs: {}, children: [] };
  const stack = [root];
  let skipping = 0;
  let nodes = 0;
  let work = 0; // also counts what is skipped, which takes time too
  let failure = null;

  // The versions inside one mc:AlternateContent: true for those that Office does not show.
  const decided = new WeakSet();
  const otherVersion = (name, tag) => {
    const parent = stack[stack.length - 1];
    if (parent.name !== 'mc:AlternateContent' || (name !== 'mc:Choice' && name !== 'mc:Fallback')) return false;
    if (decided.has(parent)) return true;
    if (name === 'mc:Choice') {
      const needs = String(tag.attributes.Requires?.value ?? '').split(/\s+/).filter(Boolean);
      if (!needs.length || !needs.every((prefix) => UNDERSTOOD.has(parser.resolve(prefix)))) return true;
    }
    decided.add(parent);
    return false;
  };

  parser.on('doctype', () => {
    failure = new ParseError('corrupt', 'This file contains a document type declaration, which is not allowed.');
    throw failure;
  });
  parser.on('opentag', (tag) => {
    work += 1;
    if (stack.length + skipping > maxDepth) {
      failure = new ParseError('corrupt', 'This file is nested too deeply to be read.');
      throw failure;
    }
    if (skipping) {
      skipping += 1;
      return;
    }
    const name = canonical(tag.prefix, tag.local, tag.uri);
    if ((skip && skip(name)) || otherVersion(name, tag)) {
      skipping = 1;
      return;
    }
    nodes += 1;
    if (nodes > maxNodes) {
      failure = new ParseError('too_large', 'This file has too many parts to be read.');
      throw failure;
    }
    const attrs = {};
    for (const attribute of Object.values(tag.attributes)) {
      work += 1;
      if (attribute.prefix === 'xmlns' || attribute.name === 'xmlns') continue;
      attrs[attribute.uri ? canonical(attribute.prefix, attribute.local, attribute.uri) : attribute.local] =
        attribute.value;
    }
    const element = { name, attrs, children: [] };
    stack[stack.length - 1].children.push(element);
    stack.push(element);
  });
  parser.on('closetag', () => {
    if (skipping) {
      skipping -= 1;
      return;
    }
    stack.pop();
  });
  const onText = (value) => {
    if (skipping || !value) return;
    const children = stack[stack.length - 1].children;
    const last = children[children.length - 1];
    if (typeof last === 'string') children[children.length - 1] = last + value;
    else children.push(value);
  };
  parser.on('text', onText);
  parser.on('cdata', onText);

  try {
    const chunk = 1 << 20;
    ctx?.takeXmlWork(1);
    for (let at = 0; at < text.length; at += chunk) {
      parser.write(text.slice(at, at + chunk));
      ctx?.takeXmlWork(work);
      ctx?.checkTime();
      work = 0;
    }
    parser.close();
  } catch (error) {
    if (error instanceof ParseError) throw error;
    if (failure) throw failure;
    throw new ParseError('corrupt', DAMAGED);
  }
  const top = root.children.find((child) => typeof child !== 'string');
  if (!top) throw new ParseError('corrupt', DAMAGED);
  return top;
}

// Walking helpers. They are iterative so that deep but allowed trees cannot overflow the stack.

export const elements = (node) => (node?.children ?? []).filter((child) => typeof child !== 'string');

export function kids(node, name) {
  return elements(node).filter((child) => child.name === name);
}

export function kid(node, name) {
  return (node?.children ?? []).find((child) => typeof child !== 'string' && child.name === name) ?? null;
}

/** First element on a path of child names, for example path(root, 'c:chart', 'c:title'). */
export function path(node, ...names) {
  let current = node;
  for (const name of names) {
    current = kid(current, name);
    if (!current) return null;
  }
  return current;
}

/**
 * All descendants with one of `names`, in document order.
 * @param {(el: XmlElement) => boolean} [stopAt] elements whose insides are not searched
 */
export function findAll(node, names, stopAt) {
  const wanted = typeof names === 'string' ? new Set([names]) : new Set(names);
  const found = [];
  const stack = [...elements(node)].reverse();
  while (stack.length) {
    const element = stack.pop();
    if (wanted.has(element.name)) found.push(element);
    if (stopAt && stopAt(element)) continue;
    const children = elements(element);
    for (let index = children.length - 1; index >= 0; index -= 1) stack.push(children[index]);
  }
  return found;
}

export function find(node, names, stopAt) {
  const wanted = typeof names === 'string' ? new Set([names]) : new Set(names);
  const stack = [...elements(node)].reverse();
  while (stack.length) {
    const element = stack.pop();
    if (wanted.has(element.name)) return element;
    if (stopAt && stopAt(element)) continue;
    const children = elements(element);
    for (let index = children.length - 1; index >= 0; index -= 1) stack.push(children[index]);
  }
  return null;
}

/** Concatenated text of all descendants named `textName` (for example 'a:t'). */
export function textOf(node, textName) {
  return findAll(node, textName)
    .map((element) => element.children.filter((child) => typeof child === 'string').join(''))
    .join('');
}

/** Text directly inside an element. */
export function ownText(node) {
  return (node?.children ?? []).filter((child) => typeof child === 'string').join('');
}
