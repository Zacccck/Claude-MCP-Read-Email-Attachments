// Turns bytes of unknown encoding into text: byte-order mark, strict UTF-8, the
// declared charset, a cheap guess for Chinese and Japanese, then windows-1252.

const LABEL_ALIASES = {
  'x-sjis': 'shift_jis',
  sjis: 'shift_jis',
  cp932: 'shift_jis',
  ms932: 'shift_jis',
  'windows-31j': 'shift_jis',
  cp936: 'gbk',
  ms936: 'gbk',
  cp950: 'big5',
  'ks_c_5601-1987': 'euc-kr',
  utf8: 'utf-8',
  unicode: 'utf-16le',
};

/** A TextDecoder for a declared charset or Windows code page, or null if unknown. */
export function decoderFor(label, fatal = false) {
  if (label === undefined || label === null || label === '') return null;
  let name = String(label).trim().toLowerCase().replace(/^["']|["']$/g, '');
  if (/^\d+$/.test(name)) name = codePageLabel(Number(name));
  name = LABEL_ALIASES[name] ?? name;
  if (!name) return null;
  try {
    return new TextDecoder(name, { fatal });
  } catch {
    return null;
  }
}

/** Windows code page number to an encoding label. */
export function codePageLabel(codePage) {
  const known = {
    65001: 'utf-8',
    1200: 'utf-16le',
    1201: 'utf-16be',
    20127: 'us-ascii',
    28591: 'iso-8859-1',
    28592: 'iso-8859-2',
    28605: 'iso-8859-15',
    932: 'shift_jis',
    936: 'gbk',
    54936: 'gb18030',
    949: 'euc-kr',
    950: 'big5',
    20866: 'koi8-r',
    21866: 'koi8-u',
    50220: 'iso-2022-jp',
    51932: 'euc-jp',
    10000: 'macintosh',
    437: 'windows-1252',
    850: 'windows-1252',
  };
  if (known[codePage]) return known[codePage];
  if (codePage >= 1250 && codePage <= 1258) return `windows-${codePage}`;
  if (codePage === 874) return 'windows-874';
  return '';
}

function bomEncoding(bytes) {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return ['utf-8', 3];
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return ['utf-16le', 2];
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return ['utf-16be', 2];
  return null;
}

/** Charset named inside the text itself: XML declaration or HTML meta tag. */
export function sniffDeclaredCharset(bytes) {
  const head = bytes.subarray(0, 4096).toString('latin1');
  const xml = /^\s*<\?xml[^>]*encoding\s*=\s*["']([\w.:-]+)["']/i.exec(head);
  if (xml) return xml[1];
  const meta = /<meta[^>]+charset\s*=\s*["']?([\w.:-]+)/i.exec(head);
  return meta ? meta[1] : '';
}

function isUtf16WithoutBom(bytes) {
  // Plain ASCII text stored as UTF-16 has a zero in every second byte.
  const sample = bytes.subarray(0, 2048);
  if (sample.length < 8) return '';
  let evenZero = 0;
  let oddZero = 0;
  for (let index = 0; index + 1 < sample.length; index += 2) {
    if (sample[index] === 0) evenZero += 1;
    if (sample[index + 1] === 0) oddZero += 1;
  }
  const pairs = Math.floor(sample.length / 2);
  if (oddZero > pairs * 0.4 && evenZero < pairs * 0.05) return 'utf-16le';
  if (evenZero > pairs * 0.4 && oddZero < pairs * 0.05) return 'utf-16be';
  return '';
}

function tryDecode(label, bytes) {
  try {
    return new TextDecoder(label, { fatal: true }).decode(bytes);
  } catch {
    return null;
  }
}

/**
 * Chinese (GB18030) or Japanese (Shift_JIS) text without a declaration. Both
 * decoders accept many byte sequences, so a guess must also look plausible.
 */
function guessEastAsian(bytes, minHigh = 4) {
  const sample = bytes.subarray(0, 64 * 1024);
  let high = 0;
  let pairedHigh = 0;
  for (let index = 0; index < sample.length; index += 1) {
    if (sample[index] < 0x80) continue;
    high += 1;
    if ((index + 1 < sample.length && sample[index + 1] >= 0x40) || (index > 0 && sample[index - 1] >= 0x80)) {
      pairedHigh += 1;
    }
  }
  if (high < minHigh) return '';

  const sjis = tryDecode('shift_jis', sample);
  if (sjis) {
    let kana = 0;
    let halfwidth = 0;
    let other = 0;
    for (const char of sjis) {
      const code = char.codePointAt(0);
      if (code < 0x80) continue;
      if (code >= 0x3040 && code <= 0x30ff) kana += 1;
      else if (code >= 0xff61 && code <= 0xff9f) halfwidth += 1;
      else other += 1;
    }
    const total = kana + halfwidth + other;
    if (total && kana / total > 0.15 && halfwidth / total < 0.1) return 'shift_jis';
  }

  if (pairedHigh / high < 0.9) return '';
  const gb = tryDecode('gb18030', sample);
  if (gb) {
    let common = 0;
    let total = 0;
    for (const char of gb) {
      const code = char.codePointAt(0);
      if (code < 0x80) continue;
      total += 1;
      if ((code >= 0x4e00 && code <= 0x9fff) || (code >= 0x3000 && code <= 0x303f) || (code >= 0xff01 && code <= 0xff5e)) {
        common += 1;
      }
    }
    if (total && common / total > 0.9) return 'gb18030';
  }
  return '';
}

/**
 * @param {Buffer} bytes
 * @param {string} [declared] charset from a header or Content-Type
 * @returns {{ text: string, encoding: string }}
 */
export function decodeText(bytes, declared = '') {
  const bom = bomEncoding(bytes);
  if (bom) return { text: new TextDecoder(bom[0]).decode(bytes.subarray(bom[1])), encoding: bom[0] };

  const utf16 = isUtf16WithoutBom(bytes);
  if (utf16) return { text: new TextDecoder(utf16).decode(bytes), encoding: utf16 };

  const utf8 = tryDecode('utf-8', bytes);
  if (utf8 !== null) return { text: utf8, encoding: 'utf-8' };

  for (const label of [declared, sniffDeclaredCharset(bytes)]) {
    const decoder = decoderFor(label);
    if (decoder && decoder.encoding !== 'utf-8') return { text: decoder.decode(bytes), encoding: decoder.encoding };
  }

  const guess = guessEastAsian(bytes);
  if (guess) return { text: new TextDecoder(guess).decode(bytes), encoding: guess };
  return { text: new TextDecoder('windows-1252').decode(bytes), encoding: 'windows-1252' };
}

// Code page 437, the historical default for zip file names.
const CP437_HIGH =
  '\u00c7\u00fc\u00e9\u00e2\u00e4\u00e0\u00e5\u00e7\u00ea\u00eb\u00e8\u00ef\u00ee\u00ec\u00c4\u00c5\u00c9\u00e6\u00c6\u00f4\u00f6\u00f2\u00fb\u00f9\u00ff\u00d6\u00dc\u00a2\u00a3\u00a5\u20a7\u0192\u00e1\u00ed\u00f3\u00fa\u00f1\u00d1\u00aa\u00ba\u00bf\u2310\u00ac\u00bd\u00bc\u00a1\u00ab\u00bb\u2591\u2592\u2593\u2502\u2524\u2561\u2562\u2556\u2555\u2563\u2551\u2557\u255d\u255c\u255b\u2510\u2514\u2534\u252c\u251c\u2500\u253c\u255e\u255f\u255a\u2554\u2569\u2566\u2560\u2550\u256c\u2567\u2568\u2564\u2565\u2559\u2558\u2552\u2553\u256b\u256a\u2518\u250c\u2588\u2584\u258c\u2590\u2580\u03b1\u00df\u0393\u03c0\u03a3\u03c3\u00b5\u03c4\u03a6\u0398\u03a9\u03b4\u221e\u03c6\u03b5\u2229\u2261\u00b1\u2265\u2264\u2320\u2321\u00f7\u2248\u00b0\u2219\u00b7\u221a\u207f\u00b2\u25a0\u00a0';

/** A file name from an archive without a declared encoding. */
export function decodeLegacyName(bytes) {
  const utf8 = tryDecode('utf-8', bytes);
  if (utf8 !== null) return utf8;
  const guess = guessEastAsian(bytes, 2);
  if (guess) return new TextDecoder(guess).decode(bytes);
  let text = '';
  for (const value of bytes) text += value < 0x80 ? String.fromCharCode(value) : CP437_HIGH[value - 0x80];
  return text;
}
