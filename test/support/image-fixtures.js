// Pictures made on the spot for the image tests. Neutral content only.

import { randomBytes } from 'node:crypto';
import { crc32 } from 'node:zlib';
import sharp from 'sharp';
import { buildPdf, renderGrey, tablePdf, text } from './pdf-fixtures.js';

/** A noisy "photo" with a camera name, GPS position and orientation 6 (turned 90 degrees). */
export async function photoWithExif({ width = 300, height = 150 } = {}) {
  const raw = randomBytes(width * height * 3);
  const tagged = await sharp(raw, { raw: { width, height, channels: 3 } })
    .jpeg()
    .withExif({ IFD0: { Make: 'ExampleCam' }, IFD3: { GPSLatitudeRef: 'N', GPSLatitude: '42/1 21/1 0/1' } })
    .toBuffer();
  return sharp(tagged).withMetadata({ orientation: 6 }).jpeg().toBuffer();
}

/** A large screenshot-like PNG of the invoice page. */
export async function screenshotPng(dpi = 200) {
  const page = await renderGrey(tablePdf(), dpi);
  return sharp(page.grey, { raw: { width: page.width, height: page.height, channels: 1 } }).png().toBuffer();
}

/** A real 10 x 10 PNG whose header claims 30000 x 30000 pixels. */
export async function giantClaimPng() {
  const png = await sharp({ create: { width: 10, height: 10, channels: 3, background: '#ffffff' } }).png().toBuffer();
  const bytes = Buffer.from(png);
  bytes.writeUInt32BE(30000, 16);
  bytes.writeUInt32BE(30000, 20);
  bytes.writeUInt32BE(crc32(bytes.subarray(12, 29)), 29); // the header stays valid, only its claim is false
  return bytes;
}

/** Three frames: red, green, blue. */
export async function animatedGif() {
  const frames = await Promise.all(
    ['#ff0000', '#00ff00', '#0000ff'].map((background) =>
      sharp({ create: { width: 64, height: 48, channels: 3, background } }).png().toBuffer()
    )
  );
  return sharp(frames, { join: { animated: true } }).gif().toBuffer();
}

/** A fax-like TIFF: page 1 and 3 say which page they are, page 2 holds the invoice table. */
export async function multiPageTiff() {
  const sources = [
    buildPdf([{ content: text(72, 720, 'Fax cover sheet for Example Corp', { size: 14 }) }]),
    tablePdf(),
    buildPdf([{ content: text(72, 720, 'Last page of this fax', { size: 14 }) }]),
  ];
  const pages = [];
  for (const source of sources) {
    const page = await renderGrey(source, 200);
    pages.push(await sharp(page.grey, { raw: { width: page.width, height: page.height, channels: 1 } }).png().toBuffer());
  }
  return sharp(pages, { join: { animated: true } }).tiff({ compression: 'deflate' }).toBuffer();
}

// A phone-style HEIC picture, 128 x 96: left half red, right half blue. Drawn for these tests.
const HEIC =
  'AAAAJGZ0eXBoZWljAAAAAG1pZjFNaVBybWlhZk1pSEJoZWljAAAByW1ldGEAAAAAAAAAIWhkbHIAAAAAAAAAAHBpY3QAAAAAAAAAAAAAAAAAAA' +
  'AAJGRpbmYAAAAcZHJlZgAAAAAAAAABAAAADHVybCAAAAABAAAADnBpdG0AAAAAAAEAAAA4aWluZgAAAAAAAgAAABVpbmZlAgAAAAABAABodmMx' +
  'AAAAABVpbmZlAgAAAQACAABFeGlmAAAAABppcmVmAAAAAAAAAA5jZHNjAAIAAQABAAAA7GlwcnAAAADLaXBjbwAAABNjb2xybmNseAACAAIABo' +
  'AAAAAMY2xsaQDLAEAAAAAUaXNwZQAAAAAAAACAAAAAYAAAAAlpcm90AAAAABBwaXhpAAAAAAMICAgAAAB3aHZjQwEBYAAAALAAAAAAAB7wAPz9' +
  '+PgAAA8DoAABABdAAQwB//8BYAAAAwCwAAADAAADAB4sCaEAAQAiQgEBAWAAAAMAsAAAAwAAAwAeoBAgYWcuSRKSXE3AgIGAIKIAAQAQRAHAZy' +
  'TATpEREkSRJEkSpAAAABlpcG1hAAAAAAAAAAEAAQaBAgOEBYYAAAAsaWxvYwAAAABEAAACAAEAAAABAAACSQAAACcAAgAAAAEAAAH9AAAATAAA' +
  'AAFtZGF0AAAAAAAAAIMAAAAGRXhpZgAATU0AKgAAAAgAAwEaAAUAAAABAAAAMgEbAAUAAAABAAAAOgEoAAMAAAABAAIAAAAAAAAAAAAZAAAAAQ' +
  'AAABkAAAABAAAAIyYBrcDHRf/4kL/79SF31bmPEDID/5L2XwIc/vsl3kNZ7pmv';
export const heicPicture = () => Buffer.from(HEIC, 'base64');

/** The same two halves in any other format. */
export async function twoHalves(format, options = {}) {
  const left = await sharp({ create: { width: 64, height: 96, channels: 3, background: '#e02020' } }).png().toBuffer();
  return sharp({ create: { width: 128, height: 96, channels: 3, background: '#2040e0' } })
    .composite([{ input: left, left: 0, top: 0 }])
    .toFormat(format, options)
    .toBuffer();
}

/** An uncompressed 24-bit Windows bitmap of the two halves. */
export async function bmpPicture() {
  const { data, info } = await sharp(await twoHalves('png')).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  const header = Buffer.alloc(54);
  header.write('BM');
  header.writeUInt32LE(54 + data.length, 2);
  header.writeUInt32LE(54, 10);
  header.writeUInt32LE(40, 14);
  header.writeInt32LE(info.width, 18);
  header.writeInt32LE(-info.height, 22); // negative: rows run from top to bottom
  header.writeUInt16LE(1, 26);
  header.writeUInt16LE(24, 28);
  header.writeUInt32LE(data.length, 34);
  const pixels = Buffer.from(data);
  for (let at = 0; at < pixels.length; at += 3) [pixels[at], pixels[at + 2]] = [pixels[at + 2], pixels[at]];
  return Buffer.concat([header, pixels]); // 128 x 3 bytes per row needs no padding
}

export async function truncatedPng() {
  const png = await screenshotPng(72);
  return png.subarray(0, Math.floor(png.length / 3));
}
