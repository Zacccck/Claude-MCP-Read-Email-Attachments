// Builds small PDFs by hand so the tests control exactly where every glyph sits.
// Content is neutral sample data only.

import { deflateSync } from 'node:zlib';

const escape = (text) => text.replace(/[\\()]/g, (char) => '\\' + char);

/** Text operators for one run of text. `matrix` is [a b c d] for rotation. */
export function text(x, y, value, { size = 11, font = 'F1', spacing = 0, matrix } = {}) {
  const position = matrix ? `${matrix.join(' ')} ${x} ${y} Tm` : `1 0 0 1 ${x} ${y} Tm`;
  return `BT /${font} ${size} Tf ${spacing} Tc ${position} (${escape(value)}) Tj ET\n`;
}

/** Places every character on its own, the way some generators letter-space titles. */
export function spacedText(x, y, value, { size = 14, gap = 4, font = 'F1' } = {}) {
  let out = '';
  let at = x;
  for (const char of value) {
    if (char !== ' ') out += text(at, y, char, { size, font });
    at += helveticaWidth(char) * size + gap;
  }
  return out;
}

// Advance widths of Helvetica in 1/1000 em for the characters used here.
const WIDTHS = {
  ' ': 278, a: 556, b: 556, c: 500, d: 556, e: 556, f: 278, g: 556, h: 556, i: 222, j: 222, k: 500, l: 222,
  m: 833, n: 556, o: 556, p: 556, q: 556, r: 333, s: 500, t: 278, u: 556, v: 500, w: 722, x: 500, y: 500,
  z: 500, W: 944, M: 833,
};
export const helveticaWidth = (char) => (WIDTHS[char] ?? 600) / 1000;

/**
 * @param {Array<{ width?: number, height?: number, rotate?: number, content?: string,
 *   images?: Array<{ name: string, width: number, height: number, grey: Buffer }>,
 *   fields?: Array<{ name: string, value?: string, rect: number[], checkbox?: boolean, checked?: boolean }> }>} pages
 */
export function buildPdf(pages, { title } = {}) {
  const objects = [];
  const add = (body) => {
    objects.push(body);
    return objects.length;
  };
  const catalog = add(null);
  const pageTree = add(null);
  const helvetica = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  const courier = add('<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>');
  // F3 maps A-Z to glyph names nobody knows, like a broken OCR layer.
  const names = Array.from({ length: 26 }, (_, index) => `/g${index + 100}`).join(' ');
  const unknown = add(`<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding << /Differences [65 ${names}] >> >>`);
  const kids = [];
  const fieldRefs = [];

  for (const page of pages) {
    const width = page.width ?? 612;
    const height = page.height ?? 792;
    const xobjects = [];
    for (const image of page.images ?? []) {
      const data = deflateSync(image.grey);
      const ref = add(
        streamObject(
          `/Type /XObject /Subtype /Image /Width ${image.width} /Height ${image.height} ` +
            `/ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode`,
          data
        )
      );
      xobjects.push(`/${image.name} ${ref} 0 R`);
    }
    const contentRef = add(streamObject('', Buffer.from(page.content ?? '', 'latin1')));
    const pageRef = objects.length + 1 + (page.fields?.length ?? 0);
    const annots = [];
    for (const field of page.fields ?? []) {
      const rect = `[${field.rect.join(' ')}]`;
      const common = `/Type /Annot /Subtype /Widget /P ${pageRef} 0 R /Rect ${rect} /T (${escape(field.name)}) /F 4`;
      const ref = field.checkbox
        ? add(`<< ${common} /FT /Btn /V /${field.checked ? 'Yes' : 'Off'} /AS /${field.checked ? 'Yes' : 'Off'} >>`)
        : add(`<< ${common} /FT /Tx /DA (/Helv 10 Tf 0 g) /V (${escape(field.value ?? '')}) >>`);
      annots.push(`${ref} 0 R`);
      fieldRefs.push(`${ref} 0 R`);
    }
    const resources =
      `<< /Font << /F1 ${helvetica} 0 R /F2 ${courier} 0 R /F3 ${unknown} 0 R >>` +
      (xobjects.length ? ` /XObject << ${xobjects.join(' ')} >>` : '') +
      ' >>';
    const ref = add(
      `<< /Type /Page /Parent ${pageTree} 0 R /MediaBox [0 0 ${width} ${height}] ` +
        (page.rotate ? `/Rotate ${page.rotate} ` : '') +
        `/Resources ${resources} /Contents ${contentRef} 0 R` +
        (annots.length ? ` /Annots [${annots.join(' ')}]` : '') +
        ' >>'
    );
    if (ref !== pageRef) throw new Error('page reference mismatch');
    kids.push(`${ref} 0 R`);
  }

  const form = fieldRefs.length
    ? ` /AcroForm << /Fields [${fieldRefs.join(' ')}] /DA (/Helv 10 Tf 0 g) /DR << /Font << /Helv ${helvetica} 0 R >> >> >>`
    : '';
  objects[catalog - 1] = `<< /Type /Catalog /Pages ${pageTree} 0 R${form} >>`;
  objects[pageTree - 1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;
  const info = title ? add(`<< /Title (${escape(title)}) >>`) : 0;

  const chunks = [Buffer.from('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n', 'latin1')];
  let length = chunks[0].length;
  const offsets = [];
  objects.forEach((body, index) => {
    offsets.push(length);
    const head = Buffer.from(`${index + 1} 0 obj\n`, 'latin1');
    const bodyBytes = Buffer.isBuffer(body) ? body : Buffer.from(body, 'latin1');
    const tail = Buffer.from('\nendobj\n', 'latin1');
    chunks.push(head, bodyBytes, tail);
    length += head.length + bodyBytes.length + tail.length;
  });
  let xref = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (const offset of offsets) xref += `${String(offset).padStart(10, '0')} 00000 n \n`;
  xref += `trailer\n<< /Size ${objects.length + 1} /Root ${catalog} 0 R${info ? ` /Info ${info} 0 R` : ''} >>\nstartxref\n${length}\n%%EOF\n`;
  chunks.push(Buffer.from(xref, 'latin1'));
  return Buffer.concat(chunks);
}

function streamObject(dictionary, data) {
  return Buffer.concat([
    Buffer.from(`<< ${dictionary} /Length ${data.length} >>\nstream\n`, 'latin1'),
    data,
    Buffer.from('\nendstream', 'latin1'),
  ]);
}

// ---- Content used by several tests ----

export const TABLE_ROWS = [
  ['Item', 'Qty', 'Unit price', 'Total'],
  ['Paper clips', '12', '0.50', '6.00'],
  ['Stapler', '', '8.25', '8.25'],
  ['Notebook A5', '3', '2.10', '6.30'],
];
const COLUMNS = [72, 240, 320, 430];

/** Content stream of an invoice page: heading, prose, a table with one empty cell. */
export function invoiceContent({ size = 11 } = {}) {
  let out = text(72, 720, 'Example Corp - Invoice 1042', { size: 16 });
  out += text(72, 696, 'Billed to alice@example.com for office supplies in March.', { size });
  let y = 660;
  for (const row of TABLE_ROWS) {
    row.forEach((cell, index) => {
      if (cell) out += text(COLUMNS[index], y, cell, { size });
    });
    y -= 20;
  }
  out += text(72, y - 10, 'Payment is due within 30 days.', { size });
  return out;
}

export const tablePdf = () => buildPdf([{ content: invoiceContent() }], { title: 'Sample invoice' });

export function letterSpacedPdf() {
  const content =
    spacedText(72, 720, 'Week of March 3', { size: 14, gap: 4 }) +
    text(72, 690, 'Team Schedule', { size: 14, spacing: 3 }) +
    text(72, 660, 'Regular words follow on this line.', { size: 11 });
  return buildPdf([{ content }]);
}

const LEFT = [
  'The left column starts here and talks',
  'about the quarterly plan for the team.',
  'Every line in this column is short and',
  'ends well before the middle of the page.',
];
const RIGHT = [
  'The right column holds a second story',
  'about shipping dates for new products.',
  'It sits beside the first column and is',
  'read only after the left one is done.',
];
export function twoColumnPdf() {
  let content = text(72, 740, 'Newsletter', { size: 16 });
  LEFT.forEach((line, index) => (content += text(72, 700 - index * 14, line, { size: 10 })));
  RIGHT.forEach((line, index) => (content += text(320, 700 - index * 14, line, { size: 10 })));
  return buildPdf([{ content }]);
}
export const TWO_COLUMNS = { LEFT, RIGHT };

/** Page 1 is stored sideways with /Rotate 90; page 2 draws its text turned by a matrix. */
export function rotatedPdf() {
  // With /Rotate 90 the viewer turns the page clockwise, so text must run bottom to top.
  let sideways = '';
  ['Rotated page heading', 'Second line of the rotated page'].forEach((line, index) => {
    sideways += text(100 + index * 20, 72, line, { size: 12, matrix: [0, 1, -1, 0] });
  });
  const turned = text(500, 700, 'Upside down text line', { size: 12, matrix: [-1, 0, 0, -1] });
  return buildPdf([
    { width: 612, height: 792, rotate: 90, content: sideways },
    { content: turned },
  ]);
}

export function formPdf() {
  const content =
    text(72, 720, 'Registration form', { size: 14 }) +
    text(72, 690, 'Name:') +
    text(72, 660, 'Email:') +
    text(72, 630, 'Subscribe:');
  return buildPdf([
    {
      content,
      fields: [
        { name: 'full_name', value: 'Alice Example', rect: [140, 685, 400, 700] },
        { name: 'email', value: 'alice@example.com', rect: [140, 655, 400, 670] },
        { name: 'subscribe', checkbox: true, checked: true, rect: [140, 625, 155, 640] },
        { name: 'notes', value: '', rect: [140, 595, 400, 610] },
      ],
    },
  ]);
}

/** Many short pages, each saying which page it is. */
export function longPdf(count) {
  return buildPdf(
    Array.from({ length: count }, (_, index) => ({ content: text(72, 720, `This is page number ${index + 1}.`) }))
  );
}

export function hugePagePdf() {
  return buildPdf([{ width: 200000, height: 200000, content: text(100, 199000, 'Tiny text on a giant page', { size: 400 }) }]);
}

/** A page whose only content is a grey picture, the way scanners write PDFs. */
export function imagePage({ width, height, grey, pageWidth = 612, pageHeight = 792 }) {
  return {
    width: pageWidth,
    height: pageHeight,
    images: [{ name: 'Im1', width, height, grey }],
    content: `q ${pageWidth} 0 0 ${pageHeight} 0 0 cm /Im1 Do Q\n`,
  };
}

export function damagedPdf() {
  const bytes = Buffer.from('%PDF-1.7\n' + 'x'.repeat(400) + '\n1 0 obj << /Type /Catalog /Pages 9 0 R', 'latin1');
  return bytes;
}

export function truncatedPdf() {
  const full = tablePdf();
  return full.subarray(0, Math.floor(full.length * 0.3));
}

// ---- fixtures that need PDFium itself: rendered scans and encryption ----

let pdfiumPromise = null;
async function pdfium() {
  pdfiumPromise ??= (async () => {
    const { readFile } = await import('node:fs/promises');
    const { createRequire } = await import('node:module');
    const { init } = await import('@embedpdf/pdfium');
    const require = createRequire(import.meta.url);
    const lib = await init({ wasmBinary: await readFile(require.resolve('@embedpdf/pdfium/pdfium.wasm')) });
    lib.PDFiumExt_Init();
    return lib;
  })();
  return pdfiumPromise;
}

async function withDocument(bytes, use) {
  const lib = await pdfium();
  const heap = lib.pdfium;
  const pointer = heap.wasmExports.malloc(bytes.length);
  heap.HEAPU8.set(bytes, pointer);
  const doc = lib.FPDF_LoadMemDocument(pointer, bytes.length, '');
  if (!doc) throw new Error('fixture did not load');
  try {
    return await use(lib, doc);
  } finally {
    lib.FPDF_CloseDocument(doc);
    heap.wasmExports.free(pointer);
  }
}

/** Renders page 1 of a PDF to grey pixels, like a scanner would see it. */
export async function renderGrey(bytes, dpi = 200, pageIndex = 0) {
  return withDocument(bytes, (lib, doc) => {
    const page = lib.FPDF_LoadPage(doc, pageIndex);
    const width = Math.round((lib.FPDF_GetPageWidthF(page) * dpi) / 72);
    const height = Math.round((lib.FPDF_GetPageHeightF(page) * dpi) / 72);
    const bitmap = lib.FPDFBitmap_CreateEx(width, height, 1, 0, 0);
    lib.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff);
    lib.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0x08);
    const stride = lib.FPDFBitmap_GetStride(bitmap);
    const source = lib.FPDFBitmap_GetBuffer(bitmap);
    const grey = Buffer.alloc(width * height);
    for (let row = 0; row < height; row += 1) {
      grey.set(lib.pdfium.HEAPU8.subarray(source + row * stride, source + row * stride + width), row * width);
    }
    lib.FPDFBitmap_Destroy(bitmap);
    lib.FPDF_ClosePage(page);
    return { width, height, grey };
  });
}

/** The invoice page as a picture-only page. */
export async function scannedInvoicePage(dpi = 200) {
  const picture = await renderGrey(tablePdf(), dpi);
  return imagePage(picture);
}

/** Page 1 text, page 2 a scan of the invoice, page 3 text. */
export async function mixedPdf() {
  return buildPdf([
    { content: text(72, 720, 'Cover letter from Example Corp.') },
    await scannedInvoicePage(),
    { content: text(72, 720, 'Closing page with typed text.') },
  ]);
}

export async function scannedPdf(pages = 1) {
  const page = await scannedInvoicePage();
  return buildPdf(Array.from({ length: pages }, () => page));
}

/** Saves a copy protected with a user password (PDFium picks the cipher). */
export async function encryptedPdf(password = 'example-secret') {
  return withDocument(tablePdf(), (lib, doc) => {
    if (!lib.EPDF_SetEncryption(doc, password, password + '-owner', -1)) throw new Error('encryption failed');
    const writer = lib.PDFiumExt_OpenFileWriter();
    if (!lib.PDFiumExt_SaveAsCopy(doc, writer)) throw new Error('save failed');
    const size = lib.PDFiumExt_GetFileWriterSize(writer);
    const pointer = lib.pdfium.wasmExports.malloc(size);
    lib.PDFiumExt_GetFileWriterData(writer, pointer, size);
    const bytes = Buffer.from(lib.pdfium.HEAPU8.slice(pointer, pointer + size));
    lib.pdfium.wasmExports.free(pointer);
    lib.PDFiumExt_CloseFileWriter(writer);
    return bytes;
  });
}

/** The invoice scan with an invisible text layer whose characters cannot be mapped. */
export async function garbageLayerPdf() {
  const page = await scannedInvoicePage();
  const layer = 'BT 3 Tr /F3 11 Tf 1 0 0 1 72 600 Tm (QWERTYUIOP ASDFGHJKL ZXCVBNM QWERTY) Tj ET\n';
  return buildPdf([{ ...page, content: page.content + layer }]);
}

/** One page with more characters than the layout step takes on. */
export function crowdedPdf(lines = 1100) {
  let content = '';
  for (let index = 0; index < lines; index += 1) {
    content += text(20, 780 - (index % 110) * 7, `Row ${index} ` + 'abcdefghij'.repeat(5), { size: 5 });
  }
  return buildPdf([{ content }]);
}
