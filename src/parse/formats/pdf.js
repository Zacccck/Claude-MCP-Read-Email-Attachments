import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { ParseError } from '../errors.js';
import { layoutText } from '../layout.js';
import { formatRanges, nextRange, ocrImages, selectPages } from '../ocr.js';

// PDFs are read with PDFium compiled to WebAssembly (@embedpdf/pdfium), which
// gives per-character boxes, rendering, passwords and form fields.

const packages = createRequire(import.meta.url);

const FPDF_ERR_PASSWORD = 4;
const FPDF_ANNOT = 0x01;
const FPDF_GRAYSCALE = 0x08;
const FPDF_PRINTING = 0x800;
const BITMAP_GREY = 1;
const BITMAP_BGR = 2;
const OBJECT_IMAGE = 3;
const OBJECT_FORM = 5;
const ANNOT_WIDGET = 20;
const FIELD_CHECKBOX = 2;
const FIELD_RADIO = 3;
const FIELD_PUSHBUTTON = 1;
const FIELD_SIGNATURE = 7;

const MAX_LAYOUT_GLYPHS = 60_000; // per page; beyond that the plain text stream is used
const MAX_PLAIN_CHARS = 1_000_000;
const OCR_DPI = 300;
// A loose glyph box spans ascent to descent, about 1.17 em for common fonts.
const EM_PER_GLYPH_HEIGHT = 1 / 1.17;

let library = null;
async function loadPdfium() {
  library ??= (async () => {
    const { init } = await import('@embedpdf/pdfium');
    const wasmBinary = await readFile(packages.resolve('@embedpdf/pdfium/pdfium.wasm'));
    const lib = await init({ wasmBinary });
    lib.PDFiumExt_Init();
    return lib;
  })();
  return library;
}

/** Small helpers around raw pointers into PDFium's memory. */
function memory(lib) {
  const module = lib.pdfium;
  const scratch = module.wasmExports.malloc(64);
  return {
    module,
    scratch,
    alloc: (size) => module.wasmExports.malloc(size),
    free: (pointer) => pointer && module.wasmExports.free(pointer),
    f32: (pointer, index = 0) => module.getValue(pointer + index * 4, 'float'),
    f64: (pointer, index = 0) => module.getValue(pointer + index * 8, 'double'),
    /** Calls a PDFium getter that fills a UTF-16 buffer and returns its byte length. */
    utf16(read, maxBytes = 8192) {
      const length = read(0, 0);
      if (!(length > 2)) return '';
      const size = Math.min(length, maxBytes);
      const pointer = module.wasmExports.malloc(size);
      try {
        read(pointer, size);
        return module.UTF16ToString(pointer, size);
      } finally {
        module.wasmExports.free(pointer);
      }
    },
  };
}

export async function parse(input, ctx) {
  const lib = await loadPdfium();
  const mem = memory(lib);
  const { options } = ctx;
  const view = options.view ?? 'auto';

  const bytesPointer = mem.alloc(input.bytes.length);
  if (!bytesPointer) throw new ParseError('memory', 'This PDF is too large to open.');
  mem.module.HEAPU8.set(input.bytes, bytesPointer);
  const password = typeof options.password === 'string' ? options.password : '';
  const doc = lib.FPDF_LoadMemDocument(bytesPointer, input.bytes.length, password);
  if (!doc) {
    const code = lib.FPDF_GetLastError();
    mem.free(bytesPointer);
    if (code === FPDF_ERR_PASSWORD) {
      if (password) throw new ParseError('wrong_password', 'The password for this PDF is not correct.');
      throw new ParseError(
        'encrypted',
        'This PDF is protected with a password. Ask again and pass the password to open it.'
      );
    }
    throw new ParseError('corrupt', 'This PDF seems to be damaged and could not be opened.');
  }

  const formInfo = lib.PDFiumExt_OpenFormFillInfo();
  const form = formInfo ? lib.PDFiumExt_InitFormFillEnvironment(doc, formInfo) : 0;
  try {
    return await readDocument({ lib, mem, doc, form, ctx, view });
  } finally {
    if (form) lib.PDFiumExt_ExitFormFillEnvironment(form);
    if (formInfo) lib.PDFiumExt_CloseFormFillInfo(formInfo);
    lib.FPDF_CloseDocument(doc);
    mem.free(bytesPointer);
  }
}

async function readDocument({ lib, mem, doc, form, ctx, view }) {
  const { limits, options } = ctx;
  const total = lib.FPDF_GetPageCount(doc);
  if (!(total > 0)) throw new ParseError('corrupt', 'This PDF has no pages that could be read.');
  const selected = selectPages(options.pages, total);
  const reading = selected.slice(0, limits.maxPdfTextPages);
  const skipped = selected.slice(limits.maxPdfTextPages);

  const withPage = (number, use) => {
    const page = lib.FPDF_LoadPage(doc, number - 1);
    if (!page) return use(null);
    if (form) lib.FORM_OnAfterLoadPage(page, form);
    try {
      return use(page);
    } finally {
      if (form) lib.FORM_OnBeforeClosePage(page, form);
      lib.FPDF_ClosePage(page);
    }
  };

  const pages = new Map(); // number -> { text, fields, scan }
  const pageImages = [];
  for (const number of reading) {
    ctx.checkTime();
    const result = withPage(number, (page) => {
      if (!page) return { text: '(This page could not be read.)', fields: [], scan: false };
      const glyphs = readGlyphs(lib, mem, page);
      const scan = isScan(lib, mem, page, glyphs);
      return {
        text: scan ? '' : glyphsToText(glyphs),
        fields: form ? readFields(lib, mem, page, form) : [],
        scan,
        layerText: scan ? glyphsToText(glyphs) : '',
      };
    });
    pages.set(number, result);
    if (view === 'page_images' && pageImages.length < limits.maxPageImages && ctx.wantsImage()) {
      const raw = withPage(number, (page) => page && renderPage(lib, mem, page, form, { maxEdge: limits.maxImageEdge, limits }));
      if (raw && (await ctx.addImage({ pixels: raw, label: `page ${number}` }))) pageImages.push(number);
    }
  }

  // Scanned pages, in page order, within the OCR limits.
  const scans = reading.filter((number) => pages.get(number).scan);
  let ocrCount = 0;
  if (scans.length) {
    let shown = 0;
    const ocr = await ocrImages(ctx, {
      total,
      numbers: scans,
      perPage: true,
      render: async (number) => withPage(number, (page) => page && renderPage(lib, mem, page, form, { ocr: true, limits })),
      afterPage: async (number) => {
        if (view !== 'auto' || shown >= limits.maxScanImages || !ctx.wantsImage()) return;
        const raw = withPage(number, (page) => page && renderPage(lib, mem, page, form, { maxEdge: limits.maxImageEdge, limits }));
        if (raw && (await ctx.addImage({ pixels: raw, label: `scanned page ${number}` }))) shown += 1;
      },
    });
    for (const number of scans) {
      const page = pages.get(number);
      if (ocr.texts.has(number)) {
        ocrCount += 1;
        page.text = ocr.texts.get(number) || page.layerText || '(No text was found on this scanned page.)';
      } else {
        page.text = page.layerText || '(This page is a scan and was not read; see the notes.)';
        page.unread = !page.layerText;
      }
    }
  }

  const parts = [];
  for (const number of reading) {
    const page = pages.get(number);
    parts.push(`--- Page ${number} of ${total} ---`);
    parts.push(page.text.trim() || '(This page has no text.)');
    if (page.fields.length) {
      parts.push('', 'Form fields on this page:', ...page.fields.map(({ name, value }) => `  ${name}: ${value}`));
    }
  }

  if (skipped.length) {
    ctx.note(
      `${skipped.length === 1 ? 'Page' : 'Pages'} ${formatRanges(skipped)} ${skipped.length === 1 ? 'was' : 'were'} not read (at most ${limits.maxPdfTextPages} pages are read per request). ` +
        `Ask again with pages "${nextRange(skipped, limits.maxPdfTextPages)}" to continue.`
    );
  }
  if (view === 'page_images') {
    const missing = reading.filter((number) => !pageImages.includes(number));
    if (missing.length) {
      const chunk = Math.max(1, Math.min(limits.maxPageImages, pageImages.length || limits.maxPageImages));
      ctx.note(
        `Pictures were made of ${pageImages.length ? `pages ${formatRanges(pageImages)} only` : 'no pages'}. ` +
          `Ask again with pages "${nextRange(missing, chunk)}" and view "page_images" for more.`
      );
    }
  }

  const unreadPages = reading.filter((number) => pages.get(number).unread).length;
  return {
    kind: 'pdf',
    text: parts.join('\n'),
    meta: { pages: total, pagesRead: reading.length - unreadPages, ocrPages: ocrCount },
  };
}

// ---- text ----

/** Every visible character with its loose box, turned so its text runs left to right. */
function readGlyphs(lib, mem, page) {
  const textPage = lib.FPDFText_LoadPage(page);
  if (!textPage) return { items: [], plain: '', real: 0, bad: 0 };
  try {
    const count = lib.FPDFText_CountChars(textPage);
    if (count > MAX_LAYOUT_GLYPHS) {
      const chars = Math.min(count, MAX_PLAIN_CHARS);
      const pointer = mem.alloc((chars + 1) * 2);
      try {
        const written = lib.FPDFText_GetText(textPage, 0, chars, pointer);
        const plain = written > 0 ? mem.module.UTF16ToString(pointer, written * 2) : '';
        return { items: [], plain, real: count, bad: 0 };
      } finally {
        mem.free(pointer);
      }
    }
    const items = [];
    let real = 0;
    let bad = 0;
    const box = mem.scratch;
    for (let index = 0; index < count; index += 1) {
      if (lib.FPDFText_IsGenerated(textPage, index) === 1) continue;
      const code = lib.FPDFText_GetUnicode(textPage, index);
      if (code <= 32 || code === 0xa0 || (code >= 0x2000 && code <= 0x200b) || code === 0x3000) continue;
      real += 1;
      if (
        lib.FPDFText_HasUnicodeMapError(textPage, index) === 1 ||
        code === 0xfffd ||
        (code >= 0xe000 && code <= 0xf8ff) ||
        code > 0x10ffff ||
        (code >= 0xd800 && code <= 0xdfff) ||
        code < 0x20
      ) {
        bad += 1;
        continue;
      }
      if (!lib.FPDFText_GetLooseCharBox(textPage, index, box)) continue;
      const left = mem.f32(box, 0);
      const top = mem.f32(box, 1);
      const right = mem.f32(box, 2);
      const bottom = mem.f32(box, 3);
      const angle = lib.FPDFText_GetCharAngle(textPage, index);
      let char = String.fromCodePoint(code);
      if (code >= 0xfb00 && code <= 0xfb06) char = char.normalize('NFKC');
      items.push(turn(char, [left, right], [bottom, top], angle >= 0 ? angle : 0));
    }
    return { items, plain: '', real, bad };
  } finally {
    lib.FPDFText_ClosePage(textPage);
  }
}

/**
 * Turns a box so the character's writing direction becomes +x, then flips y so
 * lines are ordered top-down. PDFium measures the angle clockwise.
 */
function turn(text, [left, right], [bottom, top], angle) {
  const quarter = Math.round(angle / (Math.PI / 2));
  const snapped = Math.abs(angle - quarter * (Math.PI / 2)) < 0.05 ? quarter * (Math.PI / 2) : angle;
  const dx = Math.cos(snapped);
  const dy = -Math.sin(snapped);
  let x0 = Infinity;
  let x1 = -Infinity;
  let y0 = Infinity;
  let y1 = -Infinity;
  for (const [x, y] of [[left, bottom], [left, top], [right, bottom], [right, top]]) {
    const along = x * dx + y * dy;
    const up = -x * dy + y * dx;
    x0 = Math.min(x0, along);
    x1 = Math.max(x1, along);
    y0 = Math.min(y0, -up);
    y1 = Math.max(y1, -up);
  }
  const direction = Math.round((((snapped * 180) / Math.PI) % 360) / 15) * 15;
  return { text, x0, x1, y0, y1, direction: (direction + 360) % 360 };
}

function glyphsToText(glyphs) {
  if (glyphs.plain) return glyphs.plain.replace(/\r\n?/g, '\n').replace(/\n{3,}/g, '\n\n');
  // Text in the most common direction first, then any rotated text.
  const groups = new Map();
  for (const item of glyphs.items) {
    if (!groups.has(item.direction)) groups.set(item.direction, []);
    groups.get(item.direction).push(item);
  }
  return [...groups.values()]
    .sort((a, b) => b.length - a.length)
    .map((items) => layoutText(items, { emPerHeight: EM_PER_GLYPH_HEIGHT }))
    .filter(Boolean)
    .join('\n\n');
}

/** A scan shows pictures but has little real text, or its text layer is garbage. */
function isScan(lib, mem, page, glyphs) {
  const good = glyphs.real - glyphs.bad;
  if (glyphs.real >= 20 && glyphs.bad / glyphs.real > 0.5) return true;
  if (good >= 50) return false;
  const width = lib.FPDF_GetPageWidthF(page);
  const height = lib.FPDF_GetPageHeightF(page);
  if (!(width > 0 && height > 0)) return false;
  const covered = imageArea(lib, mem, page, width, height);
  return covered / (width * height) >= 0.15;
}

/** Area covered by pictures, including pictures inside form objects. Rotation is ignored here. */
function imageArea(lib, mem, page, width, height) {
  const box = mem.scratch;
  let area = 0;
  let budget = 2000;
  const visit = (count, get, depth) => {
    for (let index = 0; index < count && budget > 0; index += 1, budget -= 1) {
      const object = get(index);
      if (!object) continue;
      const type = lib.FPDFPageObj_GetType(object);
      if (type === OBJECT_IMAGE) {
        if (!lib.FPDFPageObj_GetBounds(object, box, box + 4, box + 8, box + 12)) continue;
        const w = Math.min(mem.f32(box, 2), Math.max(width, height)) - Math.max(mem.f32(box, 0), 0);
        const h = Math.min(mem.f32(box, 3), Math.max(width, height)) - Math.max(mem.f32(box, 1), 0);
        if (w > 0 && h > 0) area += w * h;
      } else if (type === OBJECT_FORM && depth < 3) {
        visit(lib.FPDFFormObj_CountObjects(object), (at) => lib.FPDFFormObj_GetObject(object, at), depth + 1);
      }
    }
  };
  visit(lib.FPDFPage_CountObjects(page), (at) => lib.FPDFPage_GetObject(page, at), 0);
  return Math.min(area, width * height);
}

// ---- form fields ----

function readFields(lib, mem, page, form) {
  const fields = [];
  const seen = new Set();
  const count = Math.min(lib.FPDFPage_GetAnnotCount(page), 500);
  for (let index = 0; index < count; index += 1) {
    const annot = lib.FPDFPage_GetAnnot(page, index);
    if (!annot) continue;
    try {
      if (lib.FPDFAnnot_GetSubtype(annot) !== ANNOT_WIDGET) continue;
      const type = lib.FPDFAnnot_GetFormFieldType(form, annot);
      if (type === FIELD_PUSHBUTTON || type === FIELD_SIGNATURE) continue;
      const name = clip(mem.utf16((pointer, size) => lib.FPDFAnnot_GetFormFieldName(form, annot, pointer, size)), 200);
      let value;
      if (type === FIELD_CHECKBOX || type === FIELD_RADIO) {
        if (!lib.FPDFAnnot_IsChecked(form, annot)) continue;
        const exported = mem.utf16((pointer, size) => lib.FPDFAnnot_GetFormFieldExportValue(form, annot, pointer, size));
        value = type === FIELD_RADIO && exported ? clip(exported, 200) : 'checked';
      } else {
        value = clip(mem.utf16((pointer, size) => lib.FPDFAnnot_GetFormFieldValue(form, annot, pointer, size), 16384), 4000);
      }
      value = value.replace(/\s+/g, ' ').trim();
      const key = `${name}\u0000${value}`;
      if (!value || seen.has(key)) continue;
      seen.add(key);
      fields.push({ name: name || '(unnamed field)', value });
    } finally {
      lib.FPDFPage_CloseAnnot(annot);
    }
  }
  return fields;
}

const clip = (text, length) => (text.length > length ? text.slice(0, length) + '...' : text);

// ---- rendering ----

/**
 * Renders a page to raw pixels: grey at up to 300 dpi for OCR, or colour with
 * the longest edge at `maxEdge` for pictures. Never more than maxOcrPixels.
 */
function renderPage(lib, mem, page, form, { ocr = false, maxEdge = 0, limits }) {
  const width = lib.FPDF_GetPageWidthF(page);
  const height = lib.FPDF_GetPageHeightF(page);
  if (!(width > 0 && height > 0)) return null;
  let scale = ocr ? OCR_DPI / 72 : maxEdge / Math.max(width, height);
  scale = Math.min(scale, Math.sqrt(limits.maxOcrPixels / (width * height)));
  const w = Math.floor(width * scale);
  const h = Math.floor(height * scale);
  if (w < 8 || h < 8 || w > 20000 || h > 20000) return null;

  const channels = ocr ? 1 : 3;
  const bitmap = lib.FPDFBitmap_CreateEx(w, h, ocr ? BITMAP_GREY : BITMAP_BGR, 0, 0);
  if (!bitmap) return null;
  try {
    lib.FPDFBitmap_FillRect(bitmap, 0, 0, w, h, 0xffffffff);
    const flags = FPDF_ANNOT | FPDF_PRINTING | (ocr ? FPDF_GRAYSCALE : 0);
    lib.FPDF_RenderPageBitmap(bitmap, page, 0, 0, w, h, 0, flags);
    if (form) lib.FPDF_FFLDraw(form, bitmap, page, 0, 0, w, h, 0, flags);
    const stride = lib.FPDFBitmap_GetStride(bitmap);
    const source = lib.FPDFBitmap_GetBuffer(bitmap);
    const heap = mem.module.HEAPU8;
    const data = Buffer.allocUnsafe(w * h * channels);
    for (let row = 0; row < h; row += 1) {
      const from = source + row * stride;
      data.set(heap.subarray(from, from + w * channels), row * w * channels);
    }
    if (!ocr) {
      for (let at = 0; at < data.length; at += 3) {
        const blue = data[at];
        data[at] = data[at + 2];
        data[at + 2] = blue;
      }
    }
    return { data, info: { width: w, height: h, channels } };
  } finally {
    lib.FPDFBitmap_Destroy(bitmap);
  }
}
