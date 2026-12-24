import { createHash } from 'node:crypto';
import { ParseError } from './errors.js';

// Pictures found inside documents: skip the tiny ones, send each once, larger first.

const MIN_BYTES = 2 * 1024;
const MIN_EDGE = 48;
const MIN_AREA = 120 * 120;

export function sniffImageType(bytes) {
  if (!bytes || bytes.length < 12) return '';
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'image/jpeg';
  if (bytes.readUInt32BE(0) === 0x89504e47) return 'image/png';
  if (bytes.toString('latin1', 0, 4) === 'GIF8') return 'image/gif';
  if (bytes.toString('latin1', 0, 4) === 'RIFF' && bytes.toString('latin1', 8, 12) === 'WEBP') return 'image/webp';
  if (bytes.toString('latin1', 0, 2) === 'BM') return 'image/bmp';
  if (bytes.readUInt32BE(0) === 0x49492a00 || bytes.readUInt32BE(0) === 0x4d4d002a) return 'image/tiff';
  return '';
}

/** Width and height from the header, without decoding. Null when unknown. */
export function imageSize(bytes, type = sniffImageType(bytes)) {
  try {
    if (type === 'image/png') return { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
    if (type === 'image/gif') return { width: bytes.readUInt16LE(6), height: bytes.readUInt16LE(8) };
    if (type === 'image/bmp') return { width: bytes.readInt32LE(18), height: Math.abs(bytes.readInt32LE(22)) };
    if (type === 'image/jpeg') {
      let at = 2;
      for (let steps = 0; steps < 500 && at + 9 < bytes.length; steps += 1) {
        if (bytes[at] !== 0xff) return null;
        const marker = bytes[at + 1];
        const length = bytes.readUInt16BE(at + 2);
        if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
          return { width: bytes.readUInt16BE(at + 7), height: bytes.readUInt16BE(at + 5) };
        }
        at += 2 + length;
      }
    }
  } catch {
    return null;
  }
  return null;
}

/** Logos, bullets, tracking pixels and lines are not worth a picture slot. */
export function isTinyImage(bytes) {
  if (bytes.length < MIN_BYTES) return true;
  const size = imageSize(bytes);
  if (!size) return false;
  return size.width < MIN_EDGE || size.height < MIN_EDGE || size.width * size.height < MIN_AREA;
}

/**
 * @param {object} ctx
 * @param {Array<{ key?: string, size?: number, label: string, bytes?: Buffer, load?: () => Buffer | Promise<Buffer> }>} candidates
 */
export async function sendPictures(ctx, candidates) {
  if (!ctx.wantsImage()) return;
  const seenKeys = new Set();
  const list = candidates.filter((candidate) => {
    if (!candidate) return false;
    if (candidate.key && seenKeys.has(candidate.key)) return false;
    if (candidate.key) seenKeys.add(candidate.key);
    return true;
  });
  list.sort((a, b) => (b.size ?? b.bytes?.length ?? 0) - (a.size ?? a.bytes?.length ?? 0));

  const seenHashes = new Set();
  let tried = 0;
  for (const candidate of list) {
    if (!ctx.wantsImage() || tried >= 60) break;
    if ((candidate.size ?? MIN_BYTES) < MIN_BYTES) continue;
    tried += 1;
    ctx.checkTime();
    let bytes;
    try {
      bytes = candidate.bytes ?? (await candidate.load());
    } catch (error) {
      if (error instanceof ParseError && (error.code === 'timeout' || error.code === 'too_large')) {
        if (error.code === 'timeout') throw error;
        continue;
      }
      continue;
    }
    if (!bytes) continue;
    if (!sniffImageType(bytes) || isTinyImage(bytes)) continue;
    const hash = createHash('sha1').update(bytes).digest('hex');
    if (seenHashes.has(hash)) continue;
    seenHashes.add(hash);
    await ctx.addImage({ bytes, label: candidate.label });
  }
}
