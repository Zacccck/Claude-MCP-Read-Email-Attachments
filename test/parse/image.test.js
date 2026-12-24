import assert from 'node:assert/strict';
import { test } from 'node:test';
import sharp from 'sharp';
import { parseAttachment } from '../../src/parse/dispatch.js';
import { prepareImage } from '../../src/parse/formats/image.js';
import { LIMITS } from '../../src/parse/limits.js';
import * as fixtures from '../support/image-fixtures.js';
import { seconds } from '../support/seconds.js';

const prepare = (bytes, limits = {}) => prepareImage({ bytes, limits: { ...LIMITS, ...limits } });
const read = (bytes, options = {}, limits = {}) =>
  parseAttachment({ bytes, filename: 'picture', contentType: '', options, limits: { ...LIMITS, ...limits } });
const rejects = (promise, code) => assert.rejects(promise, (error) => error.name === 'ParseError' && error.code === code);

test('photos are turned upright and lose every bit of metadata', async () => {
  const photo = await fixtures.photoWithExif({ width: 300, height: 150 });
  const before = await sharp(photo).metadata();
  assert.equal(before.orientation, 6);
  assert.match(before.exif.toString('latin1'), /ExampleCam/);

  const prepared = await prepare(photo);
  assert.equal(prepared.mimeType, 'image/jpeg');
  const after = await sharp(prepared.data).metadata();
  assert.deepEqual([after.width, after.height], [150, 300]);
  assert.equal(after.exif, undefined);
  assert.equal(after.icc, undefined);
  assert.equal(after.xmp, undefined);
  assert.equal(after.orientation, undefined);
});

test('screenshots stay sharp and fit the size limits', async () => {
  const prepared = await prepare(await fixtures.screenshotPng());
  assert.ok(['image/png', 'image/webp'].includes(prepared.mimeType));
  const info = await sharp(prepared.data).metadata();
  assert.equal(Math.max(info.width, info.height), LIMITS.maxImageEdge);
  assert.ok(prepared.data.length <= LIMITS.maxImageBytes);

  const tight = await prepare(await fixtures.screenshotPng(), { maxImageBytes: 8 * 1024 });
  assert.ok(tight.data.length <= 8 * 1024);
});

test('a picture claiming 30000 x 30000 pixels is refused before decoding', async () => {
  const started = Date.now();
  await rejects(prepare(await fixtures.giantClaimPng()), 'too_large');
  await rejects(read(await fixtures.giantClaimPng()), 'too_large');
  assert.ok(Date.now() - started < seconds(2));
});

test('animated GIF: the first frame only', async () => {
  const gif = await fixtures.animatedGif();
  const result = await read(gif);
  assert.match(result.text, /^Picture \(GIF, 64 x 48 pixels, animated with 3 frames, first frame shown\)\.$/);
  assert.equal(result.images.length, 1);
  const { data } = await sharp(result.images[0].data).raw().toBuffer({ resolveWithObject: true });
  assert.ok(data[0] > 200 && data[1] < 50 && data[2] < 50, 'first frame is red');
});

/** Colours in the middle of the left and the right half. */
async function halves(picture) {
  const { data, info } = await sharp(picture).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  const at = (x) => [...data.subarray((Math.floor(info.height / 2) * info.width + x) * 3).subarray(0, 3)];
  return [at(Math.floor(info.width / 4)), at(Math.floor((info.width * 3) / 4))];
}

test('every kind of picture comes out with the right colours', async () => {
  const kinds = {
    HEIC: fixtures.heicPicture(),
    BMP: await fixtures.bmpPicture(),
    AVIF: await fixtures.twoHalves('avif', { effort: 0 }),
    WebP: await fixtures.twoHalves('webp'),
    TIFF: await fixtures.twoHalves('tiff'),
    GIF: await fixtures.twoHalves('gif'),
    PNG: await fixtures.twoHalves('png'),
    JPEG: await fixtures.twoHalves('jpeg'),
  };
  for (const [name, bytes] of Object.entries(kinds)) {
    const result = await parseAttachment({ bytes, filename: `two.${name.toLowerCase()}`, contentType: '', options: {}, limits: LIMITS });
    assert.equal(result.text, `Picture (${name}, 128 x 96 pixels).`);
    const [[red, , blue], [redRight, , blueRight]] = await halves(result.images[0].data);
    assert.ok(red > 180 && blue < 90, `${name}: left half is red (${red}, ${blue})`);
    assert.ok(redRight < 90 && blueRight > 180, `${name}: right half is blue (${redRight}, ${blueRight})`);
  }
});

test('print colours, transparency and 16-bit greys become ordinary pixels', async () => {
  const see = async (bytes) => {
    const { data } = await sharp((await prepare(bytes)).data).removeAlpha().raw().toBuffer({ resolveWithObject: true });
    return [...data.subarray(0, 3)];
  };
  const red = { create: { width: 60, height: 60, channels: 3, background: '#ff0000' } };
  const print = await see(await sharp(red).toColourspace('cmyk').jpeg().toBuffer());
  assert.ok(print[0] > 180 && print[1] < 90, `print red: ${print}`);
  const glass = await see(await sharp({ create: { width: 60, height: 60, channels: 4, background: { r: 0, g: 0, b: 0, alpha: 0 } } }).png().toBuffer());
  assert.deepEqual(glass, [255, 255, 255], 'nothing at all shows as white paper, not as black');
  const grey = await see(await sharp({ create: { width: 60, height: 60, channels: 3, background: '#808080' } }).toColourspace('grey16').png().toBuffer());
  assert.ok(Math.abs(grey[0] - 128) < 6 && grey[0] === grey[1], `grey: ${grey}`);
});

test('SVG and damaged pictures give clear errors', async () => {
  await rejects(prepare(Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>')), 'unsupported');
  await rejects(prepare(Buffer.from('BM' + '\0'.repeat(60), 'latin1')), 'corrupt');
  await rejects(prepare(fixtures.heicPicture().subarray(0, 300)), 'corrupt');
  await rejects(prepare(await fixtures.truncatedPng()), 'corrupt');
  await rejects(read(await fixtures.truncatedPng()), 'corrupt');
});

test('a photo that ends in the middle is shown with a remark', async () => {
  const whole = await fixtures.photoWithExif({ width: 600, height: 400 });
  const result = await read(whole.subarray(0, Math.floor(whole.length * 0.6)));
  assert.equal(result.images.length, 1);
  assert.deepEqual(result.notes, ['A picture ends in the middle; the part that is missing is grey.']);
});

test('a small photo is not enlarged and a large one is made smaller', async () => {
  const small = await prepare(await fixtures.photoWithExif({ width: 90, height: 40 }));
  assert.deepEqual([small.width, small.height], [40, 90]);
  const large = await prepare(await fixtures.photoWithExif({ width: 3600, height: 1200 }), { maxImageBytes: 4_000_000 });
  assert.deepEqual([large.width, large.height], [523, 1568]);
});

test('a picture attachment is shown with a one-line description', async () => {
  const result = await read(await fixtures.photoWithExif());
  assert.equal(result.kind, 'image');
  assert.equal(result.text, 'Picture (JPEG, 150 x 300 pixels).');
  assert.deepEqual(result.meta, { format: 'JPEG', width: 150, height: 300 });
  assert.equal(result.images.length, 1);
});

test('view text reads a screenshot with OCR, table included', async () => {
  const result = await read(await fixtures.screenshotPng(), { view: 'text' });
  assert.equal(result.images.length, 0);
  assert.match(result.text, /^Picture \(PNG, 1700 x 2200 pixels\)\.\nExample Corp - Invoice 1042/);
  assert.match(result.text, /^Paper clips\s+12\s+0\.50\s+6\.00$/m);
  assert.match(result.text, /^Stapler\s+8\.25\s+8\.25$/m);
});

test('multi-page TIFF is read like a scanned PDF', async () => {
  const tiff = await fixtures.multiPageTiff();
  const result = await read(tiff, { pages: '2-3' }, { maxScanImages: 1 });
  assert.deepEqual(result.meta, { format: 'TIFF', pages: 3, pagesRead: 2, ocrPages: 2 });
  assert.doesNotMatch(result.text, /Page 1 of 3/);
  assert.match(result.text, /--- Page 2 of 3 ---\nExample Corp - Invoice 1042/);
  assert.match(result.text, /--- Page 3 of 3 ---\nLast page of this fax/);
  assert.equal(result.images.length, 1);
  assert.equal(result.images[0].label, 'page 2');

  const limited = await read(tiff, { view: 'text' }, { maxOcrPages: 1 });
  assert.match(limited.text, /Fax cover sheet for Example Corp/);
  assert.deepEqual(limited.notes, [
    'Pages 2-3 are scanned and were not read (at most 1 scanned page is read per request). Ask again with pages "2" to continue.',
  ]);
  await rejects(read(tiff, { pages: '9' }), 'bad_request');
});

test('OCR languages must be installed ones', async () => {
  await rejects(read(await fixtures.screenshotPng(72), { view: 'text', ocrLanguages: ['xyz'] }), 'bad_request');
});
