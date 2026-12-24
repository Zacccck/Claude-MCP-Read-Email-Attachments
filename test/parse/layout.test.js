import assert from 'node:assert/strict';
import { test } from 'node:test';
import { layoutText } from '../../src/parse/layout.js';
import { seconds } from '../support/seconds.js';

// Glyph boxes for a monospaced-ish font: every character is 6 wide, 14 tall.
function glyphs(textValue, x, y, { advance = 6, gap = 0 } = {}) {
  const out = [];
  let at = x;
  for (const char of textValue) {
    if (char !== ' ') out.push({ text: char, x0: at, x1: at + advance, y0: y, y1: y + 14 });
    at += advance + gap;
  }
  return out;
}

test('joins letter-spaced characters into words', () => {
  // 3 units between letters, a space plus 3 between words.
  const items = glyphs('Week of March', 10, 10, { gap: 3 });
  assert.equal(layoutText(items), 'Week of March');
});

test('keeps ordinary prose without extra spaces', () => {
  const items = glyphs('The quick brown fox jumps over the lazy dog.', 0, 0);
  assert.equal(layoutText(items), 'The quick brown fox jumps over the lazy dog.');
});

test('keeps table rows on one line in column order with empty cells visible', () => {
  const rows = [
    ['Name', 'Qty', 'Price'],
    ['Apples', '4', '1.20'],
    ['Pears', '', '2.00'],
  ];
  const items = [];
  rows.forEach((row, index) => {
    // Cells are given in reverse order to show that input order does not matter.
    [...row.entries()].reverse().forEach(([column, cell]) => items.push(...glyphs(cell, [0, 150, 260][column], index * 20)));
  });
  const lines = layoutText(items).split('\n');
  assert.deepEqual(lines, ['Name    Qty  Price', 'Apples  4    1.20', 'Pears        2.00']);
});

test('reads two columns of prose one after the other', () => {
  const left = ['one two three four five', 'six seven eight nine ten', 'alpha beta gamma delta eps', 'red green blue cyan pink'];
  const right = ['left side is done here', 'and the right side goes', 'on with more words in it', 'until the very end now'];
  const items = [];
  left.forEach((line, index) => items.push(...glyphs(line, 0, index * 18)));
  right.forEach((line, index) => items.push(...glyphs(line, 200, index * 18)));
  assert.equal(layoutText(items), [...left, '', ...right].join('\n'));
});

test('places words from OCR without merging them', () => {
  const words = [
    { text: 'Total', x0: 0, x1: 50, y0: 0, y1: 20 },
    { text: 'due', x0: 60, x1: 90, y0: 2, y1: 20 },
    { text: '12.00', x0: 400, x1: 450, y0: 1, y1: 21 },
  ];
  assert.equal(layoutText(words, { words: true }), 'Total due  12.00');
});

test('separates paragraphs with at most one blank line and drops duplicates', () => {
  const items = [...glyphs('First', 0, 0), ...glyphs('First', 0.4, 0.2), ...glyphs('Second', 0, 200), ...glyphs('Third', 0, 400)];
  assert.equal(layoutText(items), 'First\n\nSecond\n\nThird');
});

test('ignores empty and broken boxes', () => {
  assert.equal(layoutText([]), '');
  assert.equal(layoutText([{ text: ' ', x0: 0, x1: 1, y0: 0, y1: 1 }, { text: 'a', x0: NaN, x1: 1, y0: 0, y1: 1 }]), '');
});

test('keeps every piece when the starts of many lines run into each other', () => {
  // Each line starts a little further right, so all starts count as one column.
  const items = [...glyphs('left', 0, 0), ...glyphs('right', 45, 0)];
  for (let index = 1; index <= 8; index += 1) items.push(...glyphs('step', index * 7, index * 18));
  assert.equal(layoutText(items).split('\n')[0], 'left  right');
});

test('a page of tens of thousands of loose letters takes a moment, not minutes', () => {
  const spread = [];
  for (let line = 0; line < 4; line += 1) {
    for (let index = 0; index < 10_000; index += 1) spread.push({ text: 'x', x0: index * 3, x1: index * 3 + 0.6, y0: line * 1.2, y1: line * 1.2 + 1 });
  }
  const stairs = Array.from({ length: 30_000 }, (_, index) => ({ text: 'x', x0: index * 2, x1: index * 2 + 1, y0: index * 2, y1: index * 2 + 1 }));
  const started = Date.now();
  layoutText(spread);
  assert.ok(layoutText(stairs).length < 20_000_000, 'letters far to the right do not drag lines of spaces along');
  assert.ok(Date.now() - started < seconds(5));
});
