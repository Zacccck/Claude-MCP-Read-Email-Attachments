import { readdirSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { gunzipSync } from 'node:zlib';
import { ParseError } from './errors.js';
import { layoutText } from './layout.js';

// OCR runs Tesseract's WebAssembly core (from tesseract.js 7) directly in the
// calling thread. Language data comes from the installed @tesseract.js-data
// packages and lives only in the engine's in-memory file system.

const packages = createRequire(import.meta.url);

// With the LSTM engine both installed variants read our test scans word for word
// the same; 4.0.0_best_int is a quarter of the size (no legacy model), so it
// loads about three times faster.
const DATA_VARIANT = '4.0.0_best_int';
const OEM_LSTM_ONLY = 1;
const PSM_AUTO = 3;
const RESERVE_MS = 8_000; // left for writing the answer after the last page
// Word boxes from Tesseract cover ascenders and descenders, roughly 0.8 em.
const EM_PER_WORD_HEIGHT = 1 / 0.8;

// ---- page selection, shared by every paged format ----

const PAGES_FORM = /^\s*\d{1,7}(\s*-\s*\d{1,7})?(\s*,\s*\d{1,7}(\s*-\s*\d{1,7})?)*\s*$/;

/**
 * Page numbers (1-based, ascending) chosen by the `pages` option.
 * @param {string|undefined} spec for example '1-5,8'
 * @param {number} total
 */
export function selectPages(spec, total) {
  if (spec === undefined || spec === null || spec === '') return Array.from({ length: total }, (_, index) => index + 1);
  if (typeof spec !== 'string' || spec.length > 200 || !PAGES_FORM.test(spec)) {
    throw new ParseError('bad_request', 'The pages option should look like "1-5,8": page numbers or ranges, separated by commas.');
  }
  const chosen = new Set();
  for (const part of spec.split(',')) {
    const [from, to = from] = part.split('-').map((value) => Number(value.trim()));
    if (from < 1 || to < from) {
      throw new ParseError('bad_request', 'The pages option should look like "1-5,8": page numbers start at 1 and ranges go upwards.');
    }
    for (let page = from; page <= Math.min(to, total); page += 1) chosen.add(page);
  }
  if (!chosen.size) {
    const range = total === 1 ? 'page 1' : `pages 1 to ${total}`;
    throw new ParseError('bad_request', `This file has ${total} ${total === 1 ? 'page' : 'pages'}; ask for ${range}.`);
  }
  return [...chosen].sort((a, b) => a - b);
}

/** [3,5,6,7] -> '3, 5-7' */
export function formatRanges(numbers) {
  const parts = [];
  for (let index = 0; index < numbers.length; index += 1) {
    const start = numbers[index];
    while (numbers[index + 1] === numbers[index] + 1) index += 1;
    parts.push(start === numbers[index] ? String(start) : `${start}-${numbers[index]}`);
  }
  return parts.join(', ');
}

/** The range a reader should ask for next: the first `chunk` of the unread pages. */
export function nextRange(unread, chunk) {
  const last = unread[Math.min(unread.length, Math.max(1, chunk)) - 1];
  return unread[0] === last ? String(last) : `${unread[0]}-${last}`;
}

// ---- languages ----

function dataFolder() {
  return dirname(dirname(packages.resolve('@tesseract.js-data/eng/package.json')));
}

export function installedLanguages() {
  return readdirSync(dataFolder())
    .filter((name) => /^[a-z]{3}(_[a-z]{3,4})?$/.test(name))
    .sort();
}

/** Checks the `ocrLanguages` option against the installed language data. */
export function chooseLanguages(requested) {
  const list = Array.isArray(requested) && requested.length ? requested : ['eng'];
  const installed = installedLanguages();
  const ok = list.length <= 3 && list.every((code) => typeof code === 'string' && installed.includes(code));
  if (!ok) {
    throw new ParseError(
      'bad_request',
      `OCR languages can be up to three of: ${installed.join(', ')}.`
    );
  }
  return [...new Set(list)];
}

// ---- engine ----

/** Starts the fastest build that is installed and that this computer can run. */
async function startCore() {
  const silent = () => {};
  for (const name of ['tesseract-core-relaxedsimd-lstm', 'tesseract-core-simd-lstm', 'tesseract-core-lstm']) {
    try {
      return await packages(`tesseract.js-core/${name}.js`)({ print: silent, printErr: silent });
    } catch {
      // try the next build
    }
  }
  throw new ParseError('internal', 'Text recognition is not available right now.');
}

/** A grey picture in the plain PGM format, which Tesseract reads without decoding work. */
function toPgm({ data, info }) {
  const header = Buffer.from(`P5\n${info.width} ${info.height}\n255\n`, 'latin1');
  return Buffer.concat([header, data]);
}

/**
 * @param {string[]} languages checked codes
 * @returns {Promise<{ recognize(raw: { data: Buffer, info: { width: number, height: number, channels: number } }): Array<{ text: string, x0: number, y0: number, x1: number, y1: number, conf: number }>, close(): void }>}
 */
export async function createEngine(languages) {
  const core = await startCore();
  for (const code of languages) {
    const packed = readFileSync(join(dataFolder(), code, DATA_VARIANT, `${code}.traineddata.gz`));
    core.FS.writeFile(`/${code}.traineddata`, gunzipSync(packed));
  }
  const api = new core.TessBaseAPI();
  if (api.Init('/', languages.join('+'), OEM_LSTM_ONLY) !== 0) {
    throw new ParseError('internal', 'Text recognition is not available right now.');
  }
  api.SetPageSegMode(PSM_AUTO);
  let closed = false;

  return {
    recognize(raw) {
      if (raw.info.channels !== 1) throw new Error('grey pixels expected');
      core.FS.writeFile('/input', toPgm(raw));
      try {
        if (api.SetImageFile(1, 0) === 1) return [];
        api.Recognize(null);
        return parseTsv(api.GetTSVText(0));
      } finally {
        api.Clear();
        core.FS.unlink('/input');
      }
    },
    close() {
      if (closed) return;
      closed = true;
      try {
        api.End();
        api.delete();
      } catch {
        // the engine is thrown away with its thread anyway
      }
    },
  };
}

function parseTsv(tsv) {
  const words = [];
  for (const row of String(tsv).split('\n')) {
    const cells = row.split('\t');
    if (cells[0] !== '5' || cells.length < 12) continue;
    const [left, top, width, height, conf] = cells.slice(6, 11).map(Number);
    const text = cells.slice(11).join(' ').trim();
    if (!text || conf < 0) continue;
    words.push({ text, x0: left, y0: top, x1: left + width, y1: top + height, conf });
  }
  return words;
}

/** Word boxes to text that keeps table rows and columns. */
export function ocrWordsToText(words) {
  return layoutText(words, { words: true, emPerHeight: EM_PER_WORD_HEIGHT });
}

/**
 * Runs OCR over pages, one picture at a time, within the job's limits.
 * Pages that could not be read are returned in `unread` and explained in a note.
 *
 * @param {object} ctx parse context
 * @param {{ total: number, numbers: number[], perPage: boolean,
 *   render: (number: number) => Promise<{ data: Buffer, info: object } | null>,
 *   afterPage?: (number: number, raw: object) => Promise<void> }} job
 * @returns {Promise<{ texts: Map<number, string>, unread: number[] }>}
 */
export async function ocrImages(ctx, { numbers, perPage, render, afterPage }) {
  const { limits } = ctx;
  const languages = chooseLanguages(ctx.options.ocrLanguages);
  const texts = new Map();
  const unread = [];
  const started = Date.now();
  let outOfTime = false;
  let engine = null;
  try {
    for (const number of numbers) {
      if (texts.size >= limits.maxOcrPages) {
        unread.push(number);
        continue;
      }
      if (outOfTime || Date.now() - started > limits.ocrBudgetMs || ctx.timeLeftMs() < RESERVE_MS) {
        outOfTime = true;
        unread.push(number);
        continue;
      }
      ctx.checkTime();
      const raw = await render(number);
      if (!raw) {
        texts.set(number, '');
        continue;
      }
      engine ??= await createEngine(languages);
      texts.set(number, ocrWordsToText(engine.recognize(raw)));
      if (afterPage) await afterPage(number, raw);
    }
  } finally {
    engine?.close();
  }

  if (unread.length) {
    const which = !perPage
      ? 'The text in this picture was not read'
      : unread.length === 1
        ? `Page ${unread[0]} is scanned and was not read`
        : `Pages ${formatRanges(unread)} are scanned and were not read`;
    const why = outOfTime
      ? 'because reading scans takes a long time'
      : `(at most ${limits.maxOcrPages} scanned ${limits.maxOcrPages === 1 ? 'page is' : 'pages are'} read per request)`;
    const next = perPage ? ` Ask again with pages "${nextRange(unread, outOfTime ? Math.max(1, texts.size) : limits.maxOcrPages)}" to continue.` : '';
    ctx.note(`${which} ${why}.${next}`);
  }
  return { texts, unread };
}
