import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { ParseError } from '../errors.js';

// Pictures are decoded by ImageMagick compiled to WebAssembly. It runs in this one
// thread, has no way to reach files or the network, and a policy lets it read the
// nine formats below and nothing else: no SVG, no drawing scripts, no text formats.

const POLICY = `<?xml version="1.0" encoding="UTF-8"?>
<policymap>
  <policy domain="delegate" rights="none" pattern="*"/>
  <policy domain="filter" rights="none" pattern="*"/>
  <policy domain="path" rights="none" pattern="@*"/>
  <policy domain="path" rights="none" pattern="|*"/>
  <policy domain="coder" rights="none" pattern="*"/>
  <policy domain="coder" rights="read" pattern="{GIF,TIFF,BMP,HEIC,AVIF}"/>
  <policy domain="coder" rights="read | write" pattern="{JPEG,PNG,PNG8,WEBP,RGB,GRAY}"/>
</policymap>`;

const KINDS = {
  jpeg: { name: 'JPEG', coder: 'JPEG' },
  png: { name: 'PNG', coder: 'PNG' },
  gif: { name: 'GIF', coder: 'GIF' },
  webp: { name: 'WebP', coder: 'WEBP' },
  tiff: { name: 'TIFF', coder: 'TIFF' },
  avif: { name: 'AVIF', coder: 'AVIF' },
  heic: { name: 'HEIC', coder: 'HEIC' },
  bmp: { name: 'BMP', coder: 'BMP' },
};

const MAX_EDGE = 65_535;
const CACHE_BYTES = 700 * 1024 * 1024;
const DAMAGED = 'This picture seems to be damaged and could not be opened.';

const packages = createRequire(import.meta.url);
let loading = null;

/** Loaded on first use: a text-only job never pays for starting the decoder. */
function loadMagick(limits) {
  loading ??= (async () => {
    const magick = await import('@imagemagick/magick-wasm');
    const files = magick.ConfigurationFiles.default;
    files.policy.data = POLICY;
    await magick.initializeImageMagick(readFileSync(packages.resolve('@imagemagick/magick-wasm/magick.wasm')), files);
    const bounds = magick.ResourceLimits;
    bounds.width = BigInt(MAX_EDGE);
    bounds.height = BigInt(MAX_EDGE);
    bounds.area = BigInt(limits.maxImagePixels);
    bounds.memory = BigInt(CACHE_BYTES);
    bounds.maxMemoryRequest = BigInt(CACHE_BYTES);
    bounds.disk = 0n;
    bounds.listLength = 16n;
    bounds.time = BigInt(Math.ceil(limits.timeoutMs / 1000));
    return magick;
  })();
  return loading;
}

const startsWith = (bytes, text, offset = 0) =>
  bytes.length >= offset + text.length && bytes.toString('latin1', offset, offset + text.length) === text;

/** Format by magic bytes, or ''. Never trusts the declared type. */
function sniff(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'jpeg';
  if (startsWith(bytes, '\x89PNG\r\n\x1a\n')) return 'png';
  if (startsWith(bytes, 'GIF8')) return 'gif';
  if (startsWith(bytes, 'RIFF') && startsWith(bytes, 'WEBP', 8)) return 'webp';
  if (startsWith(bytes, 'II*\x00') || startsWith(bytes, 'MM\x00*')) return 'tiff';
  if (startsWith(bytes, 'ftyp', 4)) return /^avi[fs]$/.test(bytes.toString('latin1', 8, 12)) ? 'avif' : 'heic';
  if (startsWith(bytes, 'BM')) return 'bmp';
  return '';
}

const tooLarge = (limits) =>
  new ParseError('too_large', `This picture is too large to open (more than ${Math.round(limits.maxImagePixels / 1e6)} million pixels).`);

function toParseError(error, limits) {
  if (error instanceof ParseError) return error;
  if (/LimitExceeded|ExceedsLimit|CacheResourcesExhausted|AllocationFailed|MemoryAllocation/i.test(String(error?.message))) return tooLarge(limits);
  return new ParseError('corrupt', DAMAGED);
}

// ---- how many pages or frames: counted here, without decoding anything ----

/** Size and orientation of every page of a TIFF, from its directories. */
function tiffPages(bytes) {
  const little = bytes[0] === 0x49;
  const u16 = (at) => (little ? bytes.readUInt16LE(at) : bytes.readUInt16BE(at));
  const u32 = (at) => (little ? bytes.readUInt32LE(at) : bytes.readUInt32BE(at));
  const seen = new Set();
  const pages = [];
  let at = bytes.length >= 8 ? u32(4) : 0;
  while (at && at + 2 <= bytes.length && !seen.has(at) && pages.length < 10_000) {
    seen.add(at);
    const end = at + 2 + u16(at) * 12;
    if (end > bytes.length) break;
    const page = { width: 0, height: 0, orientation: 1 };
    for (let entry = at + 2; entry < end; entry += 12) {
      const name = { 0x100: 'width', 0x101: 'height', 0x112: 'orientation' }[u16(entry)];
      if (name) page[name] = u16(entry + 2) === 3 ? u16(entry + 8) : u32(entry + 8);
    }
    pages.push(page);
    if (end + 4 > bytes.length) break;
    at = u32(end);
  }
  return pages;
}

function countGifFrames(bytes) {
  const tableSize = (flags) => (flags & 0x80 ? 3 * 2 ** ((flags & 7) + 1) : 0);
  const skipBlocks = (from) => {
    let at = from;
    while (at < bytes.length && bytes[at] !== 0) at += bytes[at] + 1;
    return at + 1;
  };
  let frames = 0;
  let at = 13 + tableSize(bytes[10] ?? 0);
  while (at < bytes.length) {
    if (bytes[at] === 0x21) at = skipBlocks(at + 2);
    else if (bytes[at] === 0x2c) {
      frames += 1;
      at = skipBlocks(at + 11 + tableSize(bytes[at + 9] ?? 0));
    } else break;
  }
  return frames;
}

function countWebpFrames(bytes) {
  let frames = 0;
  let at = 12;
  while (at + 8 <= bytes.length) {
    if (startsWith(bytes, 'ANMF', at)) frames += 1;
    const size = bytes.readUInt32LE(at + 4);
    at += 8 + size + (size % 2);
  }
  return frames;
}

const COUNTERS = { tiff: (bytes) => tiffPages(bytes).length, gif: countGifFrames, webp: countWebpFrames };

// ---- reading ----

const settingsFor = (magick, kind, page) =>
  new magick.MagickReadSettings({ format: KINDS[kind].coder, frameIndex: page, frameCount: 1 });

function readHeader(magick, bytes, kind, page, limits) {
  let header;
  try {
    // The library can only look ahead at the first page of a file.
    header = kind === 'tiff' ? tiffPages(bytes)[page] : magick.MagickImageInfo.create(bytes, settingsFor(magick, kind, page));
  } catch (error) {
    throw toParseError(error, limits);
  }
  const { width, height, orientation } = header ?? {};
  if (!(width > 0 && height > 0)) throw new ParseError('corrupt', DAMAGED);
  if (width * height > limits.maxImagePixels) throw tooLarge(limits);
  return { width, height, turned: orientation >= 5 };
}

/**
 * Size and kind of a picture, read from its header only.
 * @returns {Promise<{ format: string, name: string, width: number, height: number, pages: number }>}
 */
export async function readImageInfo(bytes, limits) {
  const kind = sniff(bytes);
  if (!kind) throw new ParseError('unsupported', 'This type of picture cannot be read.');
  const magick = await loadMagick(limits);
  const { width, height, turned } = readHeader(magick, bytes, kind, 0, limits);
  return {
    format: kind,
    name: KINDS[kind].name,
    width: turned ? height : width,
    height: turned ? width : height,
    pages: Math.max(1, COUNTERS[kind]?.(bytes) ?? 1),
  };
}

/** Plain pixels of a picture: red, green, blue, or one grey value. Nothing else of the file survives this. */
function toPixels(magick, image, grey) {
  image.depth = 8;
  const data = image.write(grey ? magick.MagickFormat.Gray : magick.MagickFormat.Rgb, (bytes) => Buffer.from(bytes));
  const info = { width: image.width, height: image.height, channels: grey ? 1 : 3 };
  if (data.length !== info.width * info.height * info.channels) throw new ParseError('corrupt', DAMAGED);
  return { data, info };
}

/** How much smaller a picture must become to fit: 1 or less. */
const wantedScale = ({ width, height }, { maxEdge = 0, maxPixels = 0 }) =>
  Math.min(1, maxEdge ? maxEdge / Math.max(width, height) : 1, maxPixels ? Math.sqrt(maxPixels / (width * height)) : 1);

function shrink(magick, image, wanted) {
  const scale = wantedScale(image, wanted);
  if (scale === 1) return;
  const box = Math.max(1, Math.floor(Math.max(image.width, image.height) * scale));
  image.resize(new magick.MagickGeometry(box, box));
}

/**
 * Decodes one page of a picture to upright 8-bit pixels without transparency.
 * `partial` is true when the file ends in the middle of the picture.
 * @returns {Promise<{ data: Buffer, info: { width: number, height: number, channels: number }, partial: boolean }>}
 */
export async function decodeImage(bytes, limits, { page = 0, maxEdge = 0, maxPixels = 0, grey = false } = {}) {
  const kind = sniff(bytes);
  if (!kind) throw new ParseError('unsupported', 'This type of picture cannot be read.');
  const magick = await loadMagick(limits);
  const header = readHeader(magick, bytes, kind, page, limits);
  const settings = settingsFor(magick, kind, page);
  if (kind === 'jpeg') {
    // A large photo is decoded at a fraction of its size when twice the wanted size is
    // still smaller. (The hint must never be larger than the photo: it would enlarge it.)
    const enough = 2 * wantedScale(header, { maxEdge, maxPixels });
    if (enough < 1) {
      const hint = `${Math.ceil(header.width * enough)}x${Math.ceil(header.height * enough)}`;
      settings.setDefine(magick.MagickFormat.Jpeg, 'size', hint);
    }
  }
  const image = magick.MagickImage.create();
  let partial = false;
  image.onWarning = (event) => {
    if (kind === 'jpeg' && /premature end|corrupt jpeg/i.test(String(event?.error?.message))) partial = true;
  };
  try {
    image.read(bytes, settings);
    image.autoOrient();
    if (image.hasAlpha) {
      image.backgroundColor = new magick.MagickColor(255, 255, 255);
      image.alpha(magick.AlphaAction.Remove);
      image.alpha(magick.AlphaAction.Off);
    }
    if (grey) image.grayscale();
    else if (image.colorSpace !== magick.ColorSpace.sRGB) image.colorSpace = magick.ColorSpace.sRGB;
    shrink(magick, image, { maxEdge, maxPixels });
    return { ...toPixels(magick, image, grey), partial };
  } catch (error) {
    throw toParseError(error, limits);
  } finally {
    image.dispose();
  }
}

/**
 * Few different shades means flat colours and sharp edges: screenshots, scans, charts.
 * Measured as the entropy of the brightness, 0 to 8 bits.
 */
function looksDrawn({ data, info }) {
  const counts = new Uint32Array(256);
  const pixels = info.width * info.height;
  const step = Math.max(1, Math.floor(pixels / 200_000)) * info.channels;
  let total = 0;
  for (let at = 0; at + info.channels <= data.length; at += step) {
    const value = info.channels === 1 ? data[at] : (data[at] * 54 + data[at + 1] * 183 + data[at + 2] * 19) >> 8;
    counts[value] += 1;
    total += 1;
  }
  let entropy = 0;
  for (const count of counts) if (count) entropy -= (count / total) * Math.log2(count / total);
  return entropy < 6;
}

/** Opens plain pixels as a picture, for resizing and for writing. */
function fromPixels(magick, { data, info }, use) {
  const image = magick.MagickImage.create();
  try {
    image.read(
      data,
      new magick.MagickReadSettings({ format: info.channels === 1 ? 'GRAY' : 'RGB', width: info.width, height: info.height, depth: 8 })
    );
    return use(image);
  } finally {
    image.dispose();
  }
}

function encode(magick, pixels, format, quality) {
  return fromPixels(magick, pixels, (image) => {
    const copy = (bytes) => Buffer.from(bytes);
    if (format === 'png') {
      const settings = new magick.QuantizeSettings();
      settings.colors = 256;
      settings.ditherMethod = magick.DitherMethod.No;
      image.quantize(settings);
      image.settings.setDefine(magick.MagickFormat.Png, 'exclude-chunks', 'all');
      return image.write(magick.MagickFormat.Png8, copy);
    }
    image.quality = quality;
    return image.write(format === 'webp' ? magick.MagickFormat.WebP : magick.MagickFormat.Jpeg, copy);
  });
}

const OUTPUT_TYPES = { jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp' };

/**
 * Turns an untrusted picture, or pixels we drew ourselves, into a small clean one for
 * the model: first frame, upright, no metadata, longest edge and size within the limits.
 * @param {{ bytes?: Buffer, pixels?: { data: Buffer, info: object }, limits: object }} source
 */
export async function prepareImage({ bytes, pixels, limits }) {
  const magick = await loadMagick(limits);
  let current = pixels ?? (await decodeImage(bytes, limits, { maxEdge: limits.maxImageEdge }));
  const partial = Boolean(current.partial);
  // Drawn pictures keep text sharp as PNG or high-quality WebP; photos compress well as JPEG.
  const tries = looksDrawn(current)
    ? [['png', 0], ['webp', 90], ['webp', 80]]
    : [['jpeg', 82], ['jpeg', 70], ['jpeg', 58]];
  const smaller = (maxEdge) =>
    fromPixels(magick, current, (image) => {
      const grey = current.info.channels === 1;
      shrink(magick, image, { maxEdge });
      return toPixels(magick, image, grey);
    });
  try {
    if (Math.max(current.info.width, current.info.height) > limits.maxImageEdge) current = smaller(limits.maxImageEdge);
    for (let round = 0; round < 6; round += 1) {
      for (const [format, quality] of tries) {
        const data = encode(magick, current, format, quality);
        if (data.length <= limits.maxImageBytes) {
          return { data, mimeType: OUTPUT_TYPES[format], width: current.info.width, height: current.info.height, partial };
        }
      }
      const edge = Math.floor(Math.max(current.info.width, current.info.height) * 0.75);
      if (edge < 64) break;
      current = smaller(edge);
    }
  } catch (error) {
    throw toParseError(error, limits);
  }
  throw new ParseError('too_large', 'This picture could not be made small enough to show.');
}

/** Picture attachments: the picture itself, or OCR text with view 'text'. */
export async function parse(input, ctx) {
  const { limits, options } = ctx;
  const info = await readImageInfo(input.bytes, limits);
  const size = `${info.width} x ${info.height} pixels`;

  if (info.format === 'tiff' && info.pages > 1) return parseMultiPage(input, ctx, info);

  const meta = { format: info.name, width: info.width, height: info.height };
  const animated = info.format !== 'tiff' && info.pages > 1;
  if (animated) meta.frames = info.pages;
  const label = `Picture (${info.name}, ${size}${animated ? `, animated with ${info.pages} frames, first frame shown` : ''}).`;

  if (options.view === 'text') {
    const { ocrImages } = await import('../ocr.js');
    const result = await ocrImages(ctx, {
      total: 1,
      numbers: [1],
      perPage: false,
      render: () => decodeImage(input.bytes, limits, { grey: true, maxPixels: limits.maxOcrPixels }),
    });
    const text = result.texts.get(1)?.trim();
    meta.ocrPages = result.texts.size;
    return { kind: 'image', text: `${label}\n${text || '(No text was found in this picture.)'}`, meta };
  }

  const wanted = ctx.wantsImage();
  const added = await ctx.addImage({ bytes: input.bytes, label: input.filename || 'picture' });
  // A picture that is the whole attachment and cannot be shown is a failure, not a footnote.
  if (wanted && !added && input.depth === 0) throw new ParseError('corrupt', DAMAGED);
  return { kind: 'image', text: label, meta };
}

/** A multi-page TIFF is read like a scanned PDF: OCR per page, a few pictures. */
async function parseMultiPage(input, ctx, info) {
  const { limits, options } = ctx;
  const { selectPages, ocrImages } = await import('../ocr.js');
  const numbers = selectPages(options.pages, info.pages);
  const pictures = options.view === 'text' ? 0 : limits.maxScanImages;
  let shown = 0;

  const result = await ocrImages(ctx, {
    total: info.pages,
    numbers,
    perPage: true,
    render: (number) =>
      decodeImage(input.bytes, limits, { page: number - 1, grey: true, maxPixels: limits.maxOcrPixels }),
    afterPage: async (number, pixels) => {
      if (shown >= pictures || !ctx.wantsImage()) return;
      if (await ctx.addImage({ pixels, label: `page ${number}` })) shown += 1;
    },
  });

  const parts = [`Multi-page picture (TIFF, ${info.pages} pages, read with OCR).`];
  for (const number of numbers) {
    if (!result.texts.has(number)) continue;
    parts.push(`--- Page ${number} of ${info.pages} ---`, result.texts.get(number).trim() || '(No text was found on this page.)');
  }
  return {
    kind: 'image',
    text: parts.join('\n'),
    meta: { format: 'TIFF', pages: info.pages, pagesRead: result.texts.size, ocrPages: result.texts.size },
  };
}
