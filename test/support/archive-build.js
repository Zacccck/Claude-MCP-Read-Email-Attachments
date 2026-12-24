// Builds archives for tests: zip by hand (including broken and hostile ones),
// 7z and tar with 7-Zip in WebAssembly, rar by hand as a stored archive.
import zlib from 'node:zlib';
import SevenZip from '7z-wasm';

/**
 * A zip written by hand so that every field can be wrong on purpose.
 * @param {Array<{ name: string|Buffer, data?: Buffer|string, method?: 0|8, declaredSize?: number, utf8?: boolean, encrypted?: boolean, raw?: Buffer }>} files
 */
export function handZip(files, { duplicateCentral = 0 } = {}) {
  const locals = [];
  const central = [];
  let offset = 0;
  const records = [];
  for (const file of files) {
    const name = Buffer.isBuffer(file.name) ? file.name : Buffer.from(file.name, 'utf8');
    const data = file.data === undefined ? Buffer.alloc(0) : Buffer.from(file.data);
    const method = file.method ?? 8;
    const compressed = file.raw ?? (method === 8 ? zlib.deflateRawSync(data) : data);
    const crc = zlib.crc32(data) >>> 0;
    const size = file.declaredSize ?? data.length;
    const flags = (file.utf8 === false ? 0 : 0x800) | (file.encrypted ? 1 : 0);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(size, 22);
    local.writeUInt16LE(name.length, 26);
    const record = Buffer.alloc(46);
    record.writeUInt32LE(0x02014b50, 0);
    record.writeUInt16LE(20, 4);
    record.writeUInt16LE(20, 6);
    record.writeUInt16LE(flags, 8);
    record.writeUInt16LE(method, 10);
    record.writeUInt32LE(crc, 16);
    record.writeUInt32LE(compressed.length, 20);
    record.writeUInt32LE(size, 24);
    record.writeUInt16LE(name.length, 28);
    record.writeUInt32LE(offset, 42);
    locals.push(local, name, compressed);
    records.push(Buffer.concat([record, name]));
    offset += 30 + name.length + compressed.length;
  }
  // Extra central records that point at the first local header (overlapping entries).
  for (let index = 0; index < duplicateCentral; index += 1) {
    const copy = Buffer.from(records[0]);
    const name = Buffer.from(`copy-${index}.bin`);
    const record = Buffer.concat([copy.subarray(0, 46), name]);
    record.writeUInt16LE(name.length, 28);
    records.push(record);
  }
  central.push(...records);
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  const count = Math.min(records.length, 0xffff);
  end.writeUInt16LE(count, 8);
  end.writeUInt16LE(count, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}

/** Raw deflate of `size` zero bytes, made in chunks so the zeros never exist at once. */
export function deflatedZeros(size) {
  const chunk = Buffer.alloc(1024 * 1024);
  const deflate = zlib.deflateRawSync;
  const parts = [];
  let left = size;
  // Each part is a non-final block that ends on a byte boundary; the last one is final.
  while (left > chunk.length) {
    parts.push(deflate(chunk, { level: 9, finishFlush: zlib.constants.Z_FULL_FLUSH }));
    left -= chunk.length;
  }
  parts.push(deflate(chunk.subarray(0, left), { level: 9 }));
  return Buffer.concat(parts);
}

/** A zip with one entry of `size` zeros. */
export function zipBomb(size, name = 'zeros.bin') {
  return handZip([{ name, raw: deflatedZeros(size), declaredSize: size, data: Buffer.alloc(0) }]);
}

/** Runs 7-Zip on files in memory and returns the archive it wrote. */
export async function sevenZipCreate(files, { type = '7z', password, headerEncryption = false, extra = [] } = {}) {
  const sz = await SevenZip({ print: () => {}, printErr: () => {} });
  const dir = '/build' + Math.random().toString(36).slice(2);
  sz.FS.mkdir(dir);
  sz.FS.chdir(dir);
  const names = [];
  for (const [name, data] of Object.entries(files)) {
    const parts = name.split('/');
    for (let depth = 1; depth < parts.length; depth += 1) {
      try {
        sz.FS.mkdir(parts.slice(0, depth).join('/'));
      } catch {
        // already there
      }
    }
    sz.FS.writeFile(name, typeof data === 'string' ? Buffer.from(data) : data);
    names.push(name);
  }
  const out = 'out.' + type;
  const args = ['a', '-t' + type, '-bd', out, ...names, ...extra];
  if (password) args.push('-p' + password);
  if (headerEncryption) args.push('-mhe=on');
  const saved = process.exitCode;
  try {
    sz.callMain(args);
  } finally {
    process.exitCode = saved;
  }
  return Buffer.from(sz.FS.readFile(out));
}

// ---------------------------------------------------------------- RAR 4, stored

function rarBlock(type, flags, body) {
  const header = Buffer.alloc(7);
  header[2] = type;
  header.writeUInt16LE(flags, 3);
  header.writeUInt16LE(7 + body.length, 5);
  const crcInput = Buffer.concat([header.subarray(2), body]);
  header.writeUInt16LE(zlib.crc32(crcInput) & 0xffff, 0);
  return Buffer.concat([header, body]);
}

/** A RAR 4 archive with uncompressed (stored) files. */
export function buildRar(files) {
  const parts = [Buffer.from([0x52, 0x61, 0x72, 0x21, 0x1a, 0x07, 0x00])];
  parts.push(rarBlock(0x73, 0, Buffer.alloc(6)));
  for (const [name, value] of Object.entries(files)) {
    const data = Buffer.from(value);
    const nameBytes = Buffer.from(name, 'latin1');
    const body = Buffer.alloc(25);
    body.writeUInt32LE(data.length, 0); // packed size
    body.writeUInt32LE(data.length, 4); // unpacked size
    body[8] = 2; // host OS: Windows... 2 = Win32
    body.writeUInt32LE(zlib.crc32(data) >>> 0, 9);
    body.writeUInt32LE(0x5c210000, 13); // DOS time
    body[17] = 20; // version needed
    body[18] = 0x30; // method: store
    body.writeUInt16LE(nameBytes.length, 19);
    body.writeUInt32LE(0x20, 21); // attributes
    parts.push(rarBlock(0x74, 0x8000, Buffer.concat([body, nameBytes])), data);
  }
  parts.push(rarBlock(0x7b, 0x4000, Buffer.alloc(0)));
  return Buffer.concat(parts);
}

/** A ustar header and content for one file, padded to 512-byte blocks. */
export function tarEntry(name, value) {
  const data = Buffer.from(value);
  const header = Buffer.alloc(512);
  header.write(name, 0, 100, 'utf8');
  header.write('0000644\0', 100);
  header.write('0000000\0', 108);
  header.write('0000000\0', 116);
  header.write(data.length.toString(8).padStart(11, '0') + '\0', 124);
  header.write('00000000000\0', 136);
  header.write('        ', 148);
  header[156] = 0x30;
  header.write('ustar\0', 257);
  header.write('00', 263);
  let sum = 0;
  for (const value8 of header) sum += value8;
  header.write(sum.toString(8).padStart(6, '0') + '\0 ', 148);
  const padding = Buffer.alloc((512 - (data.length % 512)) % 512);
  return Buffer.concat([header, data, padding]);
}

export function buildTar(files) {
  return Buffer.concat([...Object.entries(files).map(([name, data]) => tarEntry(name, data)), Buffer.alloc(1024)]);
}
