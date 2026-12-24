import { ParseError } from './errors.js';

// Characters nobody can see. Written as numbers, because the characters themselves
// would be just as invisible in this file.
const INVISIBLE_RANGES = [
  [0x00, 0x1f], [0x7f, 0x9f], // control characters
  [0xad, 0xad], [0x34f, 0x34f], [0x115f, 0x1160], [0x17b4, 0x17b5], [0x180b, 0x180f], // marks and fillers without a shape
  [0x61c, 0x61c], [0x200b, 0x200f], [0x202a, 0x202e], [0x2060, 0x206f], // zero width, and changes of the writing direction
  [0x2028, 0x2029],
  [0x3164, 0x3164], [0xffa0, 0xffa0], [0xfe00, 0xfe0f], [0xfeff, 0xfeff], [0xfff0, 0xfffb],
  [0x1d173, 0x1d17a],
  [0xe0000, 0xe0fff], // "tag" letters, which can spell out a whole English text unseen
];
const anyOf = (ranges) =>
  new RegExp(`[${ranges.map((range) => range.map((code) => `\\u{${code.toString(16)}}`).join('-')).join('')}]`, 'gu');
const INVISIBLE = anyOf(INVISIBLE_RANGES);

/** One short line for a label or a remark: nothing invisible, single spaces. */
export function cleanLine(text) {
  return String(text ?? '')
    .replace(/\s+/g, ' ')
    .replace(INVISIBLE, '')
    .replace(/ {2,}/g, ' ')
    .trim();
}

/** A name from inside a file, made safe to show and to use as one path segment. */
export function cleanName(name, fallback = 'unnamed') {
  let clean = String(name ?? '')
    .replace(INVISIBLE, '')
    .replace(/\\/g, '/')
    .replace(/!\//g, '!_/') // '!/' separates container levels in a path
    .trim();
  if (clean.length > 255) clean = clean.slice(0, 240) + '\u2026' + clean.slice(-14);
  return clean || fallback;
}

/** Last segment of a cleaned path. */
export function baseName(path) {
  const parts = String(path).split('/').filter(Boolean);
  return parts.length ? parts[parts.length - 1] : String(path);
}

/**
 * Line endings, trailing spaces, stray control characters and long runs of blank lines.
 * Lines are trimmed one by one: a pattern such as / +\n/ takes forever on a long run
 * of spaces that no line break follows.
 */
export function compactText(text) {
  return String(text ?? '')
    .replace(/\r\n?/g, '\n')
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '')
    .split('\n')
    .map((line) => line.trimEnd())
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function tableCell(value) {
  return String(value ?? '')
    .split('\n')
    .map((line) => line.trim())
    .filter((line, index, all) => line || index === 0 || index === all.length - 1)
    .join(' <br> ')
    // A bar gets a backslash in front, and backslashes that already stand there are doubled:
    // otherwise two of them cancel each other out, and the bar splits the cell.
    .replace(/\\+\|?|\|/g, (found) => (found.endsWith('|') ? found.slice(0, -1).repeat(2) + '\\|' : found))
    .replace(/\s+/g, ' ')
    .trim();
}

/** Markdown pipe table. The first row is the header. Rows are padded to the same width. */
export function markdownTable(rows) {
  const width = Math.max(0, ...rows.map((row) => row.length));
  if (!rows.length || !width) return '';
  const lines = rows.map((row) => {
    const cells = [];
    for (let index = 0; index < width; index += 1) cells.push(tableCell(row[index]));
    return '| ' + cells.join(' | ') + ' |';
  });
  lines.splice(1, 0, '|' + ' --- |'.repeat(width));
  return lines.join('\n');
}

/** Drops rows and columns that are empty in every row. */
export function trimTable(rows) {
  const keep = rows.filter((row) => row.some((cell) => String(cell ?? '').trim()));
  const width = Math.max(0, ...keep.map((row) => row.length));
  const used = [];
  for (let col = 0; col < width; col += 1) {
    if (keep.some((row) => String(row[col] ?? '').trim())) used.push(col);
  }
  return keep.map((row) => used.map((col) => row[col] ?? ''));
}

export function formatBytes(count) {
  if (!Number.isFinite(count) || count < 0) return 'unknown size';
  if (count < 1024) return `${count} bytes`;
  if (count < 1024 * 1024) return `${(count / 1024).toFixed(1)} KB`;
  return `${(count / 1024 / 1024).toFixed(1)} MB`;
}

export function formatCount(count) {
  return Number(count).toLocaleString('en-US');
}

/**
 * Parses a selection such as '1-5,8' against `total` items.
 * @returns {number[] | null} sorted 1-based numbers, or null when no selection was given
 */
export function parseRanges(spec, total) {
  if (spec === undefined || spec === null || String(spec).trim() === '') return null;
  const picked = new Set();
  for (const raw of String(spec).split(',')) {
    const part = raw.trim();
    if (!part) continue;
    const match = /^(\d{1,6})(?:\s*-\s*(\d{1,6})?)?$/.exec(part);
    if (!match) throw new ParseError('bad_request', 'The page selection could not be understood. Use a form like 1-5,8.');
    const from = Number(match[1]);
    const to = match[2] !== undefined ? Number(match[2]) : part.includes('-') ? total : from;
    if (from < 1 || to < from) {
      throw new ParseError('bad_request', 'The page selection could not be understood. Use a form like 1-5,8.');
    }
    for (let number = from; number <= Math.min(to, total); number += 1) picked.add(number);
  }
  return [...picked].sort((a, b) => a - b);
}

/** Cuts text at `max` characters, on a line break when one is close. */
export function cutText(text, max) {
  if (text.length <= max) return { text, cut: false };
  let end = max;
  const lineBreak = text.lastIndexOf('\n', max);
  if (lineBreak > max * 0.8) end = lineBreak;
  return { text: text.slice(0, end).trimEnd(), cut: true };
}

const LIST_ITEM = /^\s*(?:[-*\u2022] |\d+\. |[a-z]{1,4}\. )/i;

/** Blocks separated by a blank line, list items that follow each other by a single line break. */
export function joinBlocks(blocks) {
  let out = '';
  let previous = null;
  for (const block of blocks) {
    if (!block || !block.trim()) continue;
    if (previous !== null) out += LIST_ITEM.test(previous) && LIST_ITEM.test(block) ? '\n' : '\n\n';
    out += block;
    previous = block;
  }
  return out;
}
