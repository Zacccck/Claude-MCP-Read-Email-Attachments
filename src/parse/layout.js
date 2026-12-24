// Turns positioned glyphs or words into plain text that keeps the page's layout:
// table rows stay on one line with their cells lined up by character position,
// letter-spaced words come out as normal words, and two-column prose is read
// one column at a time. A pure function: no PDF or OCR knowledge in here.
//
// Input boxes use a top-down frame where text runs left to right (callers turn
// rotated text first). Units are arbitrary but must be the same on both axes.

/**
 * @typedef {object} Item
 * @property {string} text one glyph, or one word when `words` is true
 * @property {number} x0
 * @property {number} x1
 * @property {number} y0 top
 * @property {number} y1 bottom
 *
 * @param {Item[]} items
 * @param {{ words?: boolean, emPerHeight?: number }} [options]
 *   words: items are whole words (OCR). emPerHeight: font size per box height.
 * @returns {string}
 */
export function layoutText(items, { words = false, emPerHeight = 1 } = {}) {
  const clean = items.filter(
    (item) =>
      item.text &&
      item.text.trim() &&
      [item.x0, item.x1, item.y0, item.y1].every(Number.isFinite) &&
      item.x1 >= item.x0 &&
      item.y1 > item.y0
  );
  if (!clean.length) return '';
  const lines = buildLines(clean).map((line) => splitLine(line, { words, emPerHeight }));
  const cell = medianOf(clean.map((item) => (item.x1 - item.x0) / Math.max(1, words ? [...item.text].length : 1)));
  const blocks = splitColumns(lines);
  return blocks
    .map((block) => renderBlock(block, Math.max(cell * 0.95, 1e-6)))
    .filter(Boolean)
    .join('\n\n');
}

// ---- lines ----

function buildLines(items) {
  const sorted = [...items].sort((a, b) => center(a) - center(b) || a.x0 - b.x0);
  const lines = [];
  let current = null;
  for (const item of sorted) {
    const height = item.y1 - item.y0;
    // Small marks such as '-' or '.' sit inside the line's band, so overlap decides, not centres.
    const overlap = current ? Math.min(item.y1, current.y1) - Math.max(item.y0, current.y0) : 0;
    if (current && overlap >= Math.min(height, current.height) * 0.5) {
      current.items.push(item);
      current.center += (center(item) - current.center) / current.items.length;
      current.y0 = Math.min(current.y0, item.y0);
      current.y1 = Math.max(current.y1, item.y1);
      current.height = current.y1 - current.y0;
    } else {
      current = { items: [item], center: center(item), y0: item.y0, y1: item.y1, height };
      lines.push(current);
    }
  }
  return lines;
}

const center = (item) => (item.y0 + item.y1) / 2;

/** Splits one line into segments (separated by wide gaps) made of words. */
function splitLine(line, { words, emPerHeight }) {
  const items = dedupe([...line.items].sort((a, b) => a.x0 - b.x0));
  const em = medianOf(items.map((item) => item.y1 - item.y0)) * emPerHeight;
  const gaps = [];
  for (let index = 1; index < items.length; index += 1) gaps.push(items[index].x0 - items[index - 1].x1);

  // Letter-spaced text has a steady gap between letters; words are a step wider.
  const tracking = words ? 0 : clamp(medianOf(gaps.filter((gap) => gap > -0.2 * em)), 0, 0.6 * em);
  const wordGap = words ? -Infinity : tracking + 0.15 * em;
  const segmentGap = words ? 1.2 * em : Math.max(1.0 * em, 2 * tracking + 0.6 * em);

  const segments = [];
  let segment = null;
  let word = null;
  items.forEach((item, index) => {
    const gap = index ? gaps[index - 1] : Infinity;
    if (!segment || gap > segmentGap) {
      word = { text: item.text, x0: item.x0, x1: item.x1 };
      segment = { words: [word], x0: item.x0, x1: item.x1 };
      segments.push(segment);
    } else if (gap > wordGap) {
      word = { text: item.text, x0: item.x0, x1: item.x1 };
      segment.words.push(word);
    } else {
      word.text += item.text;
      word.x1 = Math.max(word.x1, item.x1);
    }
    segment.x1 = Math.max(segment.x1, item.x1);
  });
  return { y0: line.y0, y1: line.y1, height: line.y1 - line.y0, segments };
}

/** Drops glyphs drawn twice on the same spot (fake bold, shadows). */
function dedupe(items) {
  const out = [];
  for (const item of items) {
    const last = out[out.length - 1];
    if (
      last &&
      last.text === item.text &&
      Math.abs(last.x0 - item.x0) < (item.x1 - item.x0) * 0.3 + 0.01 &&
      Math.abs(center(last) - center(item)) < (item.y1 - item.y0) * 0.3
    ) {
      continue;
    }
    out.push(item);
  }
  return out;
}

// ---- columns of prose ----

/**
 * Finds runs of lines that share an empty vertical gutter with prose on both
 * sides and splits them into a left and a right block. Tables have gutters
 * too, but their cells hold few words, so they stay together.
 */
function splitColumns(lines) {
  const gutter = findGutter(lines);
  if (gutter === null) return [lines];
  const pieces = [];
  let run = [];
  const flush = () => {
    if (!run.length) return;
    const left = [];
    const right = [];
    for (const line of run) {
      const leftSegments = line.segments.filter((segment) => segment.x1 <= gutter);
      const rightSegments = line.segments.filter((segment) => segment.x0 >= gutter);
      if (leftSegments.length) left.push({ ...line, segments: leftSegments });
      if (rightSegments.length) right.push({ ...line, segments: rightSegments });
    }
    if (proseLike(left) && proseLike(right)) pieces.push({ blocks: [...splitColumns(left), ...splitColumns(right)] });
    else pieces.push({ lines: run });
    run = [];
  };
  for (const line of lines) {
    if (line.segments.some((segment) => segment.x0 < gutter && segment.x1 > gutter)) {
      flush();
      pieces.push({ lines: [line] });
    } else {
      run.push(line);
    }
  }
  flush();
  // Lines that were not split stay one block, so their columns still line up.
  const blocks = [];
  let plain = null;
  for (const piece of pieces) {
    if (piece.lines) {
      if (plain) plain.push(...piece.lines);
      else blocks.push((plain = [...piece.lines]));
    } else {
      plain = null;
      blocks.push(...piece.blocks);
    }
  }
  return blocks;
}

/**
 * Candidate gutters are the ends of the segments; the one that most lines respect wins.
 * Sorted lists and counting keep this fast on a page with tens of thousands of segments.
 */
function findGutter(lines) {
  const starts = []; // of all stretches of text
  const ends = [];
  const innerStarts = []; // of stretches with text on both sides of them in their line
  const innerEnds = [];
  const firstEnds = []; // per line with at least two stretches
  const lastStarts = [];
  let left = Infinity;
  let right = -Infinity;
  let segmentCount = 0;
  for (const line of lines) {
    segmentCount += line.segments.length;
    const stretches = [];
    for (const { x0, x1 } of line.segments) {
      const last = stretches[stretches.length - 1];
      if (last && x0 < last.x1) last.x1 = Math.max(last.x1, x1);
      else stretches.push({ x0, x1 });
    }
    stretches.forEach(({ x0, x1 }, index) => {
      left = Math.min(left, x0);
      right = Math.max(right, x1);
      starts.push(x0);
      ends.push(x1);
      if (index > 0 && index < stretches.length - 1) {
        innerStarts.push(x0);
        innerEnds.push(x1);
      }
    });
    if (stretches.length > 1) {
      firstEnds.push(stretches[0].x1);
      lastStarts.push(stretches[stretches.length - 1].x0);
    }
  }
  const width = right - left;
  if (lines.length < 4 || segmentCount < 6 || !(width > 0)) return null;
  for (const list of [starts, ends, innerStarts, innerEnds, firstEnds, lastStarts]) list.sort(ascending);

  let best = null;
  for (const line of lines) {
    for (const segment of line.segments) {
      const x = segment.x1 + 1e-6;
      if (x <= left + width * 0.2 || x >= right - width * 0.2) continue;
      // Lines with text across x, and lines with text on both sides of x but not across it.
      const crossing = countBelow(starts, x) - countUpTo(ends, x);
      if (crossing > lines.length * 0.25) continue;
      const both =
        countUpTo(firstEnds, x) - countBelow(lastStarts, x) - (countBelow(innerStarts, x) - countUpTo(innerEnds, x));
      if (both >= 3 && (!best || both - crossing > best.score)) best = { x, score: both - crossing };
    }
  }
  return best?.x ?? null;
}

function proseLike(lines) {
  if (lines.length < 3) return false;
  const words = lines.flatMap((line) => line.segments.map((segment) => segment.words.length));
  return words.reduce((sum, count) => sum + count, 0) / words.length >= 3.5;
}

// ---- rendering ----

const MAX_COLUMN = 400; // characters; text further right is no longer lined up, only kept apart

/**
 * Lines up segments that start at the same x into shared text columns. Each
 * column starts two characters after the longest text before it, so tables stay
 * aligned (an empty cell stays visible) without wide runs of spaces.
 */
function renderBlock(lines, cell) {
  if (!lines.length) return '';
  const stops = [];
  for (const x of lines.flatMap((line) => line.segments.map((segment) => segment.x0)).sort(ascending)) {
    const last = stops[stops.length - 1];
    if (last && x - last.last <= cell * 1.5) last.last = x;
    else stops.push({ first: x, last: x, pieces: [] });
  }
  const firsts = stops.map((stop) => stop.first);

  const rows = lines.map((line) => ({ line, text: '' }));
  for (const row of rows) {
    for (const segment of row.line.segments) {
      const text = segment.words.map((word) => word.text).join(' ');
      stops[countUpTo(firsts, segment.x0) - 1].pieces.push({ row, text });
    }
  }

  // Place stops left to right; every row remembers where its text ends so far.
  let column = 0;
  stops.forEach((stop, index) => {
    if (index > 0) column += Math.min(4, Math.max(1, Math.round((stop.first - stops[index - 1].first) / cell)));
    for (const { row } of stop.pieces) if (row.text) column = Math.max(column, row.text.length + 2);
    column = Math.min(column, MAX_COLUMN);
    // A row can have two pieces here, when the starts of many rows run into each other.
    for (const { row, text } of stop.pieces) {
      const at = row.text ? Math.max(column, row.text.length + 2) : column;
      row.text = row.text.padEnd(at) + text;
    }
  });

  const out = [];
  let previous = null;
  for (const row of rows) {
    const { line } = row;
    if (previous && line.y0 - previous.y1 > Math.max(line.height, previous.height) && out.at(-1) !== '') out.push('');
    out.push(row.text.trimEnd());
    previous = line;
  }
  // The block's own left margin carries no meaning.
  const indent = out.reduce((least, text) => (text ? Math.min(least, text.length - text.trimStart().length) : least), MAX_COLUMN);
  return out
    .map((text) => text.slice(indent))
    .join('\n')
    .replace(/^\n+|\n+$/g, '');
}

// ---- small helpers ----

function medianOf(values) {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const middle = sorted.length >> 1;
  return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
}

const clamp = (value, low, high) => Math.min(high, Math.max(low, value));

const ascending = (a, b) => a - b;

/** How many values of a sorted list are below x, or up to and including x. */
function countBelow(sorted, x, included = false) {
  let low = 0;
  let high = sorted.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (included ? sorted[middle] <= x : sorted[middle] < x) low = middle + 1;
    else high = middle;
  }
  return low;
}

const countUpTo = (sorted, x) => countBelow(sorted, x, true);
