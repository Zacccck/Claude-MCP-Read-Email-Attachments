import { parseDocument } from 'htmlparser2';
import { readStyles } from './css.js';
import { compactText, markdownTable } from './text-util.js';
import { HIDDEN_NOTE, UNSURE_NOTE } from './visible.js';

// HTML to readable text with Markdown tables. Text a person cannot see is left out and
// reported; css.js decides what a person sees.

const SKIPPED = new Set([
  'script', 'style', 'head', 'title', 'template', 'noscript', 'svg', 'math', 'object', 'embed',
  'iframe', 'frame', 'frameset', 'meta', 'link', 'input', 'select', 'textarea', 'canvas', 'audio', 'video', 'map',
  'datalist', 'progress', 'meter', 'noframes', 'noembed',
]);
const BLOCKS = new Set([
  'p', 'div', 'section', 'article', 'header', 'footer', 'nav', 'aside', 'main', 'blockquote', 'pre', 'ul', 'ol',
  'dl', 'dt', 'dd', 'form', 'fieldset', 'address', 'figure', 'figcaption', 'center', 'body', 'html', 'caption',
  'details', 'summary', 'legend', 'tbody', 'thead', 'tfoot',
]);
const MAX_DEPTH = 200;

const PARSE_DEPTH = 1000;
const VOID_TAGS = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'param', 'source', 'track', 'wbr']);
// Tags whose end tag may be left out; they do not reliably nest, so they are not counted.
const LOOSE_TAGS = new Set(['p', 'li', 'td', 'th', 'tr', 'dt', 'dd', 'option', 'optgroup', 'tbody', 'thead', 'tfoot', 'colgroup', 'rb', 'rt', 'rp']);

/**
 * The HTML parser slows down badly with the depth of nesting, so tags nested deeper
 * than PARSE_DEPTH are removed first; their text stays.
 */
function flattenDeepTags(html) {
  const NAME = /[a-zA-Z][a-zA-Z0-9:-]{0,60}/y;
  const out = [];
  let depth = 0;
  let removed = false;
  let copied = 0;
  // Goes from tag to tag with indexOf, so the text is read once whatever it holds.
  for (let start = html.indexOf('<'); start >= 0; start = html.indexOf('<', start)) {
    const closing = html[start + 1] === '/';
    NAME.lastIndex = start + (closing ? 2 : 1);
    const name = NAME.exec(html)?.[0].toLowerCase();
    if (!name) {
      start += 1;
      continue;
    }
    const end = html.indexOf('>', start);
    if (end < 0) break;
    const counts = !VOID_TAGS.has(name) && !LOOSE_TAGS.has(name) && html[end - 1] !== '/';
    if (counts && closing) depth = Math.max(0, depth - 1);
    const tooDeep = depth >= PARSE_DEPTH;
    if (counts && !closing) depth += 1;
    if (tooDeep) {
      out.push(html.slice(copied, start), ' ');
      copied = end + 1;
      removed = true;
    }
    start = end + 1;
  }
  return removed ? out.join('') + html.slice(copied) : html;
}

/** Puts some children of an element into a new element at the place of the first one. */
function wrap(parent, children, name) {
  const inside = new Set(children);
  const element = { type: 'tag', name, attribs: {}, children, parent };
  const out = [];
  for (const child of parent.children) {
    if (!inside.has(child)) out.push(child);
    else if (child === children[0]) out.push(element);
  }
  if (!children.length) out.push(element);
  for (const [list, owner] of [[out, parent], [children, element]]) {
    list.forEach((child, index) => Object.assign(child, { parent: owner, prev: list[index - 1] ?? null, next: list[index + 1] ?? null }));
  }
  parent.children = out;
  return element;
}

/** Browsers add html, body and tbody where a page leaves them out, and style rules count on it. */
function addLeftOutParents(document) {
  const html = document.children.find((child) => child.name === 'html') ?? wrap(document, [...document.children], 'html');
  if (!html.children.some((child) => child.name === 'body' || child.name === 'frameset')) {
    wrap(html, html.children.filter((child) => child.name !== 'head'), 'body');
  }
  const stack = [html];
  while (stack.length) {
    const node = stack.pop();
    if (node.name === 'table') {
      const loose = node.children.filter((child) => child.name === 'tr');
      if (loose.length) wrap(node, loose, 'tbody');
    }
    for (const child of node.children ?? []) if (child.children) stack.push(child);
  }
}

/** Adds what the reader should know about text that people cannot see. */
export function noteHidden(ctx, { hidden, unsure }) {
  if (hidden) ctx.note(HIDDEN_NOTE);
  if (unsure) ctx.note(UNSURE_NOTE);
}

/**
 * @param {string} html
 * @returns {{ text: string, hidden: boolean, unsure: boolean }}
 *   hidden: text that people cannot see was left out. unsure: some may have stayed in.
 */
export function htmlToText(html) {
  const document = parseDocument(flattenDeepTags(String(html)), { decodeEntities: true, lowerCaseTags: true, lowerCaseAttributeNames: true });
  addLeftOutParents(document);
  const styles = readStyles(document);
  const state = { hidden: false, unsure: false };

  /** The text of a text node, or nothing when people do not see it. */
  const shown = (node) => {
    if (!node.data.trim()) return node.data;
    const seen = styles.seen(node.parent);
    if (seen === 'no') {
      state.hidden = true;
      return '';
    }
    if (seen === 'unsure') state.unsure = true;
    return node.data;
  };

  /** All text inside an element that people see, without any layout. */
  const plainText = (node) => {
    const out = [];
    const stack = [node];
    while (stack.length) {
      const current = stack.pop();
      if (current.type === 'text') out.push(shown(current));
      else if (current.children && !SKIPPED.has(current.name)) {
        for (let index = current.children.length - 1; index >= 0; index -= 1) stack.push(current.children[index]);
      }
    }
    return out.join('');
  };

  /** True when an element is not shown with everything inside it; remembers whether text was lost. */
  const isGone = (element) => {
    if (!styles.look(element).gone) return false;
    if (!state.hidden) plainText(element);
    return true;
  };

  const render = (node, depth, context) => {
    if (node.type === 'text') {
      return context.pre ? shown(node) : shown(node).replace(/[ \t\r\n\f]+/g, ' ');
    }
    if (node.type !== 'tag' && node.type !== 'root' && node.type !== 'script' && node.type !== 'style') return '';
    const name = node.name;
    if (name && SKIPPED.has(name)) return '';
    if (name && isGone(node)) return '';
    if (depth > MAX_DEPTH) return ' ' + plainText(node).replace(/\s+/g, ' ') + ' ';
    const inner = (extra = {}) =>
      (node.children ?? []).map((child) => render(child, depth + 1, { ...context, ...extra })).join('');

    switch (name) {
      case 'br':
        return '\n';
      case 'hr':
        return '\n\n---\n\n';
      case 'h1': case 'h2': case 'h3': case 'h4': case 'h5': case 'h6': {
        const text = inner().replace(/\s+/g, ' ').trim();
        return text ? `\n\n${'#'.repeat(Number(name[1]))} ${text}\n\n` : '';
      }
      case 'li': {
        const indent = '  '.repeat(Math.max(0, (context.listDepth ?? 1) - 1));
        const marker = context.ordered ? `${(context.counter.value += 1)}. ` : '- ';
        const body = inner().trim().replace(/\n{2,}/g, '\n');
        return `\n${indent}${marker}${body}`;
      }
      case 'ul':
      case 'ol':
        return '\n' + inner({ listDepth: (context.listDepth ?? 0) + 1, ordered: name === 'ol', counter: { value: 0 } }) + '\n';
      case 'pre':
        return '\n\n' + inner({ pre: true }) + '\n\n';
      case 'a': {
        const text = inner();
        const href = String(node.attribs?.href ?? '').trim();
        const plain = text.replace(/\s+/g, ' ').trim();
        if (/^(https?:|mailto:)/i.test(href) && href.length <= 300 && plain && plain !== href && plain !== href.replace(/^mailto:/i, '')) {
          return `${text} (${href})`;
        }
        return text;
      }
      case 'img': {
        const alt = String(node.attribs?.alt ?? '').replace(/\s+/g, ' ').trim();
        if (!alt) return '';
        // The words of a picture that is a dot, or not visible, were written for nobody.
        const dot = [node.attribs.width, node.attribs.height].some((size) => /^\s*[0-2](px)?\s*$/i.test(size ?? ''));
        if (dot || styles.look(node).visibility !== 'visible') {
          state.hidden = true;
          return '';
        }
        return ` [image: ${alt}] `;
      }
      case 'td':
      case 'th':
        return ' ' + inner() + ' ';
      case 'table':
        return renderTable(node, depth, context);
      default:
        if (BLOCKS.has(name) || name === 'tr') return '\n' + inner() + '\n';
        return inner();
    }
  };

  const renderTable = (table, depth, context) => {
    const rows = [];
    const collect = (node) => {
      for (const child of node.children ?? []) {
        if (child.type !== 'tag') continue;
        if (child.name === 'tr') rows.push(child);
        else if (['thead', 'tbody', 'tfoot'].includes(child.name) && !isGone(child)) collect(child);
      }
    };
    collect(table);
    const cellNodes = rows.filter((row) => !isGone(row)).map((row) =>
      (row.children ?? []).filter((cell) => cell.type === 'tag' && (cell.name === 'td' || cell.name === 'th'))
    );
    const hasNested = cellNodes.some((cells) => cells.some((cell) => hasDescendant(cell, 'table')));
    const width = Math.max(0, ...cellNodes.map((cells) => cells.length));
    const layout =
      hasNested || width < 2 || cellNodes.length < 2 || String(table.attribs?.role ?? '').toLowerCase() === 'presentation';
    if (layout) {
      // Layout tables (very common in email) read better as plain blocks.
      return '\n' + cellNodes.map((cells) => cells.map((cell) => render(cell, depth + 1, context)).join('\n')).join('\n') + '\n';
    }
    const grid = cellNodes.map((cells) => {
      const out = [];
      for (const cell of cells) {
        const text = compactText(render(cell, depth + 1, { ...context, pre: false }));
        out.push(text);
        const span = Math.min(Math.max(Number(cell.attribs?.colspan ?? 1) || 1, 1), 50);
        for (let extra = 1; extra < span; extra += 1) out.push('');
      }
      return out;
    });
    const caption = (table.children ?? []).find((child) => child.name === 'caption');
    const title = caption ? plainText(caption).replace(/\s+/g, ' ').trim() + '\n' : '';
    return '\n\n' + title + markdownTable(grid) + '\n\n';
  };

  const raw = render(document, 0, {});
  const text = compactText(
    raw
      .split('\n')
      .map((line) => {
        if (line.startsWith('|')) return line;
        const indent = /^ *(?=(?:- |\d+\. ))/.exec(line.replace(/^\s+(?=\S)/, (space) => space.replace(/\t/g, '  ')))?.[0] ?? '';
        return indent + line.replace(/[ \t]+/g, ' ').trim();
      })
      .join('\n')
  );
  return { text, hidden: state.hidden, unsure: state.unsure || (styles.unsure && text !== '') };
}

function hasDescendant(node, name) {
  const stack = [...(node.children ?? [])];
  while (stack.length) {
    const current = stack.pop();
    if (current.name === name) return true;
    for (const child of current.children ?? []) stack.push(child);
  }
  return false;
}
