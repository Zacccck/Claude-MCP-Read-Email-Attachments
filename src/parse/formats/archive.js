import { openZip, readZipEntry } from '../zip.js';
import { SevenZipSession, encryptedError } from '../sevenzip.js';
import { assignPaths, openSelected, renderOverview } from '../container.js';
import { getExtension } from '../detect.js';
import { baseName } from '../text-util.js';
import { ParseError } from '../errors.js';

// Archives. Plain zip files go through our own reader; everything else (and zip
// files with a password or unusual compression) through 7-Zip in WebAssembly.
// A compressed tar (.tar.gz, .tgz...) is one container.

const JUNK = /(^|\/)(__MACOSX\/|\.DS_Store$|Thumbs\.db$|desktop\.ini$|\._[^/]*$)/i;
const SINGLE_STREAM = new Set(['gzip', 'bzip2', 'xz', 'lzma', 'z', 'zstd', 'lz4', 'lzip']);
const TAR_NAME = /\.(tgz|tbz2?|txz|tlz|tar\.(gz|bz2|xz|lzma|z|zst|lz))$/i;

export async function parse(input, ctx) {
  const password = ctx.options.password;
  if (input.type === 'zip') {
    const zip = openZip(input.bytes);
    const files = zip.entries.filter((entry) => !entry.isDir && !entry.isSymlink && !JUNK.test(entry.name));
    const openDocument = await asOpenDocument(input, ctx, files);
    if (openDocument) return openDocument;
    const needs7z = files.some((entry) => entry.encrypted || (entry.method !== 0 && entry.method !== 8));
    if (!needs7z) {
      if (zip.truncated) ctx.note('This archive has an extreme number of files; only part of the list was read.');
      const entries = files.map((entry) => ({
        name: entry.name,
        size: entry.size,
        load: () => readZipEntry(input.bytes, entry, ctx),
      }));
      return finish({ input, ctx, entries, kind: 'zip' });
    }
    if (files.some((entry) => entry.encrypted) && !password) throw encryptedError();
  }
  return openWith7z(input, ctx, password);
}

/** OpenDocument files whose 'mimetype' entry is not the first one still open as documents. */
async function asOpenDocument(input, ctx, files) {
  if (input.select?.length) return null;
  const mimetype = files.find((entry) => entry.name === 'mimetype');
  if (!mimetype || !files.some((entry) => entry.name === 'content.xml') || mimetype.compressedSize > 200) return null;
  let value;
  try {
    value = readZipEntry(input.bytes, mimetype, ctx, { maxBytes: 200 }).toString('latin1');
  } catch {
    return null;
  }
  if (value.includes('opendocument.spreadsheet')) return (await import('./sheet.js')).parse(input, ctx);
  if (/opendocument\.(text|presentation)/.test(value)) return (await import('./odf.js')).parse(input, ctx);
  return null;
}

async function openWith7z(input, ctx, password) {
  const session = await SevenZipSession.create(ctx);
  // The name only matters to 7-Zip for single-file formats such as .gz, where it
  // becomes the name of the file inside.
  const ext = getExtension(input.filename).replace(/[^a-z0-9]/g, '') || 'bin';
  const stem = String(input.filename ?? '').replace(/\.[^.]*$/, '').replace(/[^A-Za-z0-9._ -]/g, '_').slice(0, 80) || 'archive';
  let archive = session.writeInput(`${stem}.${ext}`, input.bytes);
  let type;
  let entries;
  try {
    ({ type, entries } = session.list(archive, password));
  } catch (error) {
    if (error instanceof ParseError && error.code === 'corrupt' && headersEncrypted(input.bytes)) {
      if (password) throw new ParseError('wrong_password', 'The password is wrong.');
      throw encryptedError();
    }
    throw error;
  }
  let counted = true;
  let kind = type || 'archive';

  // A compressed tar: unpack the tar once, then read it as the container.
  if (SINGLE_STREAM.has(type) && entries.length === 1) {
    const only = entries[0];
    if (/\.tar$/i.test(only.path) || TAR_NAME.test(input.filename)) {
      const tar = session.extract(archive, only, password, { maxBytes: ctx.limits.maxExpandedBytes });
      if (tar.length >= 512 && tar.toString('latin1', 257, 262) === 'ustar') {
        archive = session.writeInput('inner.tar', tar);
        ({ entries } = session.list(archive, password));
        kind = `tar.${type === 'gzip' ? 'gz' : type}`;
        counted = false; // these bytes were counted when the tar was unpacked
      } else if (!/\.tar$/i.test(only.path)) {
        return finish({ input, ctx, kind, entries: [{ name: only.path, size: tar.length, load: () => tar }] });
      }
    }
  }

  const files = entries.filter((entry) => !entry.folder && !entry.link && !JUNK.test(entry.path));
  if (files.some((entry) => entry.encrypted) && !password) throw encryptedError();

  const cache = new Map();
  const list = files.map((entry) => ({
    name: entry.path,
    size: entry.size,
    load: () => {
      if (!cache.has(entry)) {
        cache.set(entry, session.extract(archive, entry, password, { maxBytes: ctx.limits.maxEntryBytes, count: counted }));
      }
      return cache.get(entry);
    },
  }));

  // With a password, try it on the first file before showing anything.
  if (password && files.some((entry) => entry.encrypted) && !input.select?.length) {
    const first = list[files.findIndex((entry) => entry.encrypted)];
    try {
      first.load();
    } catch (error) {
      if (error instanceof ParseError && ['wrong_password', 'timeout'].includes(error.code)) throw error;
    }
  }
  return finish({ input, ctx, entries: list, kind });
}

/** 7z and RAR archives whose file list itself is encrypted. */
function headersEncrypted(bytes) {
  if (bytes.length < 40) return false;
  const signature = bytes.toString('latin1', 0, 8);
  if (bytes.readUInt32BE(0) === 0x377abcaf) {
    const offset = 32 + Number(bytes.readBigUInt64LE(12));
    if (offset >= bytes.length || bytes[offset] !== 0x17) return false;
    // An encoded header whose coder is AES-256 (06 F1 07 01).
    return bytes.subarray(offset, offset + 64).includes(Buffer.from([0x06, 0xf1, 0x07, 0x01]));
  }
  if (signature === 'Rar!\x1a\x07\x01\x00') {
    let at = 12;
    while (at < 16 && bytes[at] & 0x80) at += 1; // header size, a variable-length number
    return bytes[at + 1] === 4; // archive encryption header
  }
  if (signature.startsWith('Rar!\x1a\x07\x00')) return bytes[9] === 0x73 && (bytes.readUInt16LE(10) & 0x80) !== 0;
  return false;
}

async function finish({ input, ctx, entries, kind }) {
  assignPaths(entries);
  if (input.select?.length) return openSelected({ input, ctx, entries });
  const title = `${kind.toUpperCase()} archive "${baseName(cleanTitle(input.filename))}" with files`;
  const overview = await renderOverview({ input, ctx, entries, title });
  if (!entries.length) ctx.note('This archive holds no files.');
  return {
    kind,
    text: overview.text,
    meta: { files: entries.length, entries: overview.entries, listed: Math.min(entries.length, ctx.limits.maxEntriesListed) },
  };
}

function cleanTitle(name) {
  return String(name ?? 'archive').replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069"]/g, '').slice(0, 120) || 'archive';
}

