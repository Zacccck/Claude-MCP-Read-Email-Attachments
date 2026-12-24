import CFB from 'cfb';

// Looks at the bytes first. The sender controls the name and the declared type,
// so those only decide between kinds of plain text.

const startsWith = (bytes, signature, offset = 0) =>
  bytes.length >= offset + signature.length && signature.every((value, index) => bytes[offset + index] === value);

const ascii = (text) => [...text].map((char) => char.charCodeAt(0));

export function getExtension(filename = '') {
  const match = /\.([A-Za-z0-9]{1,8})$/.exec(String(filename).trim());
  return match ? match[1].toLowerCase() : '';
}

/** File names from a zip's central directory. Nothing is decompressed. */
export function listZipNames(bytes, maxNames = 5000) {
  const names = [];
  const lowest = Math.max(0, bytes.length - 22 - 0xffff);
  let end = -1;
  for (let at = bytes.length - 22; at >= lowest; at -= 1) {
    if (bytes.readUInt32LE(at) === 0x06054b50) {
      end = at;
      break;
    }
  }
  if (end < 0) return names;
  let at = bytes.readUInt32LE(end + 16);
  while (names.length < maxNames && at + 46 <= bytes.length && bytes.readUInt32LE(at) === 0x02014b50) {
    const nameLength = bytes.readUInt16LE(at + 28);
    const extraLength = bytes.readUInt16LE(at + 30);
    const commentLength = bytes.readUInt16LE(at + 32);
    names.push(bytes.toString('utf8', at + 46, at + 46 + nameLength));
    at += 46 + nameLength + extraLength + commentLength;
  }
  return names;
}

function detectZip(bytes) {
  const names = new Set(listZipNames(bytes));
  if (names.has('[Content_Types].xml')) {
    if (names.has('word/document.xml')) return 'docx';
    if (names.has('ppt/presentation.xml')) return 'pptx';
    if (names.has('xl/workbook.xml') || names.has('xl/workbook.bin')) return 'sheet';
    for (const name of names) {
      if (/^word\/document\d*\.xml$/i.test(name)) return 'docx';
    }
  }
  if (names.has('mimetype') && names.has('content.xml')) {
    const head = bytes.toString('latin1', 0, Math.min(bytes.length, 200));
    if (head.includes('opendocument.spreadsheet')) return 'sheet';
    if (head.includes('opendocument.presentation')) return 'odp';
    if (head.includes('opendocument.text')) return 'odt';
  }
  return 'zip';
}

function detectOle(bytes) {
  let paths;
  try {
    paths = CFB.read(bytes, { type: 'buffer' }).FullPaths;
  } catch {
    return 'unsupported';
  }
  const root = new Set(
    paths.map((path) => path.split('/')).filter((parts) => parts.length === 2).map((parts) => parts[1])
  );
  if (root.has('__properties_version1.0')) return 'msg';
  if (root.has('EncryptedPackage')) return 'encrypted-office';
  if (root.has('WordDocument')) return 'doc';
  if (root.has('PowerPoint Document')) return 'ppt';
  if (root.has('Workbook') || root.has('Book')) return 'sheet';
  return 'unsupported';
}

function isTar(bytes) {
  return bytes.length >= 512 && bytes.toString('latin1', 257, 262) === 'ustar';
}

function looksLikeText(bytes) {
  const sample = bytes.subarray(0, 8192);
  if (startsWith(sample, [0xff, 0xfe]) || startsWith(sample, [0xfe, 0xff])) return true;
  let control = 0;
  for (const value of sample) {
    if (value === 0) return false;
    if (value < 32 && value !== 9 && value !== 10 && value !== 13 && value !== 12 && value !== 27) control += 1;
  }
  return control <= sample.length * 0.02;
}

const HTML_EXTENSIONS = new Set(['html', 'htm', 'xhtml', 'mht', 'mhtml']);

/** @returns {string} key of PARSERS in dispatch.js, or 'unsupported' / 'encrypted-office' */
export function detectType({ bytes, filename = '', contentType = '' }) {
  const ext = getExtension(filename);
  const declared = String(contentType).toLowerCase().split(';')[0].trim();

  if (startsWith(bytes, ascii('%PDF-'))) return 'pdf';
  if (startsWith(bytes, [0x50, 0x4b, 0x03, 0x04]) || startsWith(bytes, [0x50, 0x4b, 0x05, 0x06])) return detectZip(bytes);
  if (startsWith(bytes, [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])) return detectOle(bytes);

  if (startsWith(bytes, ascii('Rar!\x1a\x07'))) return 'archive';
  if (startsWith(bytes, [0x37, 0x7a, 0xbc, 0xaf, 0x27, 0x1c])) return 'archive';
  if (startsWith(bytes, [0x1f, 0x8b])) return 'archive';
  if (startsWith(bytes, ascii('BZh')) && ['bz2', 'tbz', 'tbz2'].includes(ext)) return 'archive';
  if (startsWith(bytes, [0xfd, 0x37, 0x7a, 0x58, 0x5a, 0x00])) return 'archive';
  if (isTar(bytes)) return 'archive';

  if (startsWith(bytes, [0xff, 0xd8, 0xff])) return 'image';
  if (startsWith(bytes, [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) return 'image';
  if (startsWith(bytes, ascii('GIF8'))) return 'image';
  if (startsWith(bytes, ascii('RIFF')) && startsWith(bytes, ascii('WEBP'), 8)) return 'image';
  if (startsWith(bytes, [0x49, 0x49, 0x2a, 0x00]) || startsWith(bytes, [0x4d, 0x4d, 0x00, 0x2a])) return 'image';
  if (startsWith(bytes, ascii('ftyp'), 4) && /^(hei|hev|mif1|msf1|avi)/.test(bytes.toString('latin1', 8, 12))) return 'image';
  if (startsWith(bytes, ascii('BM')) && (ext === 'bmp' || declared === 'image/bmp')) return 'image';

  if (startsWith(bytes, ascii('{\\rtf'))) return 'rtf';

  // A PDF may have a little foreign data in front. This comes after all other signatures,
  // because an archive can hold a PDF in its first bytes, and a text can talk about one.
  const readable = looksLikeText(bytes);
  const saysPdf = ext === 'pdf' || declared === 'application/pdf';
  if ((saysPdf || !readable) && bytes.subarray(0, 1024).includes('%PDF-')) return 'pdf';

  if (!readable) return 'unsupported';
  if (declared === 'message/rfc822' || ext === 'eml') return 'eml';
  if (declared === 'text/html' || HTML_EXTENSIONS.has(ext)) return 'html';
  return 'text';
}
