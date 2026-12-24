import zlib from 'node:zlib';
import { ParseError } from './errors.js';
import { decodeLegacyName } from './charset.js';

// A small zip reader that trusts nothing in the file: sizes are only used to find
// the compressed bytes, every inflated byte is counted, entries may not overlap.

const DAMAGED = 'This file seems to be damaged and could not be opened.';
const MAX_RECORDS = 200_000;

function damaged() {
  return new ParseError('corrupt', DAMAGED);
}

function findEndOfCentralDirectory(bytes) {
  const lowest = Math.max(0, bytes.length - 22 - 0xffff);
  for (let at = bytes.length - 22; at >= lowest; at -= 1) {
    if (bytes[at] === 0x50 && bytes.readUInt32LE(at) === 0x06054b50) return at;
  }
  return -1;
}

function readZip64End(bytes, end) {
  const locator = end - 20;
  if (locator < 0 || bytes.readUInt32LE(locator) !== 0x07064b50) return null;
  const offset = Number(bytes.readBigUInt64LE(locator + 8));
  if (offset + 56 > bytes.length || bytes.readUInt32LE(offset) !== 0x06064b50) return null;
  return {
    count: Number(bytes.readBigUInt64LE(offset + 32)),
    directoryOffset: Number(bytes.readBigUInt64LE(offset + 48)),
  };
}

function readExtraFields(bytes, start, length) {
  const fields = new Map();
  let at = start;
  const end = Math.min(start + length, bytes.length);
  while (at + 4 <= end) {
    const id = bytes.readUInt16LE(at);
    const size = bytes.readUInt16LE(at + 2);
    if (at + 4 + size > end) break;
    if (!fields.has(id)) fields.set(id, bytes.subarray(at + 4, at + 4 + size));
    at += 4 + size;
  }
  return fields;
}

function decodeName(raw, flags, extras) {
  if (flags & 0x800) return raw.toString('utf8');
  const unicodePath = extras.get(0x7075);
  if (unicodePath && unicodePath.length > 5 && unicodePath[0] === 1) return unicodePath.subarray(5).toString('utf8');
  return decodeLegacyName(raw);
}

/**
 * Reads the central directory. Nothing is decompressed.
 * @returns {{ entries: ZipEntry[], truncated: boolean }}
 *
 * @typedef {object} ZipEntry
 * @property {number} index
 * @property {string} name decoded, not cleaned
 * @property {number} method
 * @property {boolean} encrypted
 * @property {boolean} isDir
 * @property {number} size declared, untrusted
 * @property {number} compressedSize
 * @property {number} dataStart
 */
export function openZip(bytes, { maxRecords = MAX_RECORDS } = {}) {
  const end = findEndOfCentralDirectory(bytes);
  if (end < 0) throw damaged();
  let count = bytes.readUInt16LE(end + 10);
  let directoryOffset = bytes.readUInt32LE(end + 16);
  if (count === 0xffff || directoryOffset === 0xffffffff) {
    const zip64 = readZip64End(bytes, end);
    if (zip64) ({ count, directoryOffset } = zip64);
  }
  if (directoryOffset >= bytes.length) throw damaged();

  const entries = [];
  let at = directoryOffset;
  let truncated = false;
  while (at + 46 <= bytes.length && bytes.readUInt32LE(at) === 0x02014b50) {
    if (entries.length >= maxRecords) {
      truncated = true;
      break;
    }
    const flags = bytes.readUInt16LE(at + 8);
    const method = bytes.readUInt16LE(at + 10);
    let compressedSize = bytes.readUInt32LE(at + 20);
    let size = bytes.readUInt32LE(at + 24);
    const nameLength = bytes.readUInt16LE(at + 28);
    const extraLength = bytes.readUInt16LE(at + 30);
    const commentLength = bytes.readUInt16LE(at + 32);
    const externalAttributes = bytes.readUInt32LE(at + 38);
    let localOffset = bytes.readUInt32LE(at + 42);
    const nameStart = at + 46;
    if (nameStart + nameLength > bytes.length) throw damaged();
    const extras = readExtraFields(bytes, nameStart + nameLength, extraLength);

    const zip64 = extras.get(0x0001);
    if (zip64) {
      let field = 0;
      const next = () => {
        const value = field + 8 <= zip64.length ? Number(zip64.readBigUInt64LE(field)) : -1;
        field += 8;
        return value;
      };
      if (size === 0xffffffff) size = next();
      if (compressedSize === 0xffffffff) compressedSize = next();
      if (localOffset === 0xffffffff) localOffset = next();
    }

    const raw = bytes.subarray(nameStart, nameStart + nameLength);
    const name = decodeName(raw, flags, extras);
    const isSymlink = ((externalAttributes >>> 16) & 0o170000) === 0o120000;
    entries.push({
      index: entries.length,
      name,
      method,
      flags,
      encrypted: (flags & 1) === 1,
      isDir: name.endsWith('/') || name.endsWith('\\'),
      isSymlink,
      size,
      compressedSize,
      localOffset,
      dataStart: -1,
    });
    at = nameStart + nameLength + extraLength + commentLength;
  }
  if (!entries.length && count > 0) throw damaged();

  locateData(bytes, entries);
  return { entries, truncated, declaredCount: count };
}

/** Finds where each entry's data starts and refuses entries that share bytes. */
function locateData(bytes, entries) {
  const ranges = [];
  for (const entry of entries) {
    const at = entry.localOffset;
    if (at < 0 || at + 30 > bytes.length || bytes.readUInt32LE(at) !== 0x04034b50) {
      entry.broken = true;
      continue;
    }
    const start = at + 30 + bytes.readUInt16LE(at + 26) + bytes.readUInt16LE(at + 28);
    if (start + entry.compressedSize > bytes.length || entry.compressedSize < 0) {
      entry.broken = true;
      continue;
    }
    entry.dataStart = start;
    ranges.push([at, start + entry.compressedSize]);
  }
  ranges.sort((a, b) => a[0] - b[0]);
  for (let index = 1; index < ranges.length; index += 1) {
    if (ranges[index][0] < ranges[index - 1][1]) {
      throw new ParseError(
        'corrupt',
        'This archive is built in an unusual way that is used to attack software, so it was not opened.'
      );
    }
  }
}

/**
 * Inflates one entry. Output is capped at `maxBytes` and counted against the job budget.
 * @returns {Buffer}
 */
export function readZipEntry(bytes, entry, ctx, { maxBytes = ctx.limits.maxEntryBytes } = {}) {
  ctx.checkTime();
  if (entry.broken || entry.dataStart < 0) throw damaged();
  if (entry.encrypted) {
    throw new ParseError('encrypted', 'This file is protected with a password and cannot be opened.');
  }
  const raw = bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  let out;
  if (entry.method === 0) {
    if (raw.length > maxBytes) throw tooLarge();
    out = raw;
  } else if (entry.method === 8) {
    try {
      out = zlib.inflateRawSync(raw, { maxOutputLength: Math.max(1, maxBytes) });
    } catch (error) {
      if (error?.code === 'ERR_BUFFER_TOO_LARGE' || error instanceof RangeError) {
        // The work was done, so it counts against the budget of the job.
        ctx.takeExpanded(maxBytes);
        throw tooLarge();
      }
      throw damaged();
    }
  } else {
    throw new ParseError('unsupported', 'A file inside uses a kind of compression that cannot be read.');
  }
  ctx.takeExpanded(out.length);
  return out;
}

function tooLarge() {
  return new ParseError('too_large', 'A file inside is too large to be opened.');
}

/**
 * Index of an opened zip for Office packages: lookup by part name, case-insensitive.
 */
export class ZipIndex {
  constructor(bytes, ctx) {
    this.bytes = bytes;
    this.ctx = ctx;
    const { entries, truncated } = openZip(bytes, { maxRecords: 50_000 });
    if (truncated) throw new ParseError('corrupt', 'This file has an unusual number of parts and was not opened.');
    this.entries = entries.filter((entry) => !entry.isDir);
    this.byName = new Map();
    for (const entry of this.entries) {
      const key = entry.name.replace(/^\/+/, '').toLowerCase();
      if (!this.byName.has(key)) this.byName.set(key, entry);
    }
  }

  get(name) {
    return this.byName.get(String(name).replace(/^\/+/, '').toLowerCase()) ?? null;
  }

  has(name) {
    return Boolean(this.get(name));
  }

  /** @returns {Buffer | null} */
  read(name, maxBytes) {
    const entry = this.get(name);
    return entry ? readZipEntry(this.bytes, entry, this.ctx, maxBytes ? { maxBytes } : undefined) : null;
  }

  names() {
    return this.entries.map((entry) => entry.name);
  }
}

/** Writes an uncompressed zip. Used to hand a checked copy to a library. */
export function buildStoredZip(files) {
  const locals = [];
  const central = [];
  let offset = 0;
  for (const { name, data } of files) {
    const nameBytes = Buffer.from(name, 'utf8');
    const crc = zlib.crc32(data) >>> 0;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x800, 6);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    const record = Buffer.alloc(46);
    record.writeUInt32LE(0x02014b50, 0);
    record.writeUInt16LE(20, 4);
    record.writeUInt16LE(20, 6);
    record.writeUInt16LE(0x800, 8);
    record.writeUInt32LE(crc, 16);
    record.writeUInt32LE(data.length, 20);
    record.writeUInt32LE(data.length, 24);
    record.writeUInt16LE(nameBytes.length, 28);
    record.writeUInt32LE(offset, 42);
    locals.push(local, nameBytes, data);
    central.push(record, nameBytes);
    offset += 30 + nameBytes.length + data.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(Math.min(files.length, 0xffff), 8);
  end.writeUInt16LE(Math.min(files.length, 0xffff), 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}
