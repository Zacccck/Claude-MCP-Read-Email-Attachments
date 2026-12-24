import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseBytes } from '../support/office-build.js';
import { buildDoc, buildPpt } from '../support/ole-build.js';

test('doc: paragraphs, field results, tables, text boxes, footnotes, comments', async () => {
  const part = await parseBytes(buildDoc(), 'memo.doc');
  assert.equal(part.kind, 'doc');
  assert.equal(
    part.text,
    [
      'Example Corp Memo',
      '',
      'Please read the policy page before Friday.',
      '',
      '| Name | Office |',
      '| --- | --- |',
      '| Alice | Boston |',
      '| Bob | Denver |',
      '',
      'End of memo.',
      '',
      'Text boxes:',
      'Box: visitors sign in.',
      '',
      'Footnotes:',
      'Footnote: dates are local.',
      '',
      'Comments:',
      'Check the office list.',
    ].join('\n')
  );
});

test('doc: a password-protected file says so', async () => {
  await assert.rejects(parseBytes(buildDoc({ encrypted: true }), 'memo.doc'), { code: 'encrypted' });
});

test('ppt: slides in list order, title first, shape text, notes, hidden slide, picture', async () => {
  const part = await parseBytes(buildPpt(), 'old.ppt');
  assert.equal(part.kind, 'ppt');
  assert.equal(
    part.text,
    [
      '## Slide 1: Quarterly review',
      '',
      'Revenue up',
      'Costs flat',
      '',
      'Text box: Example Corp',
      '',
      'Notes: Remember to thank the team.',
      '',
      '## Slide 2 (hidden): Appendix',
      '',
      'Contact alice@example.com',
    ].join('\n')
  );
  assert.deepEqual(part.meta.hiddenSlides, [2]);
  assert.deepEqual(part.images.map((image) => image.label), ['Picture 1']);
});

test('ppt: pages selects slides; encrypted file says so', async () => {
  const part = await parseBytes(buildPpt(), 'old.ppt', { options: { pages: '2' } });
  assert.match(part.text, /^## Slide 2 \(hidden\): Appendix/);
  await assert.rejects(parseBytes(buildPpt({ encrypted: true }), 'old.ppt'), { code: 'encrypted' });
});

const RTF = [
  '{\\rtf1\\ansi\\ansicpg1252\\deff0{\\fonttbl{\\f0\\fswiss Arial;}{\\f1\\fcharset134 SimSun;}}',
  '{\\colortbl;\\red0\\green0\\blue0;}{\\*\\generator Test;}{\\info{\\title Secret title}}',
  '\\pard Hello \\b bold\\b0  world caf\\\'e9.\\par',
  '\\f1 \\\'d6\\\'d0\\\'ce\\\'c4\\f0  and \\u8364? euro.\\par',
  '{\\v hidden words}visible again\\tab tabbed\\par',
  '\\trowd\\cellx1000\\cellx2000\\intbl Name\\cell Score\\cell\\row',
  '\\trowd\\cellx1000\\cellx2000\\intbl Alice\\cell 9\\cell\\row',
  '\\pard After table.\\par',
  '{\\pict\\pngblip 89504e47}{\\field{\\*\\fldinst HYPERLINK "https://example.com"}{\\fldrslt link text}}\\par',
  '}',
].join('\n');

test('rtf: code pages, Unicode, tables, hidden text, skipped groups', async () => {
  const part = await parseBytes(Buffer.from(RTF, 'latin1'), 'doc.rtf');
  assert.equal(part.kind, 'rtf');
  assert.equal(
    part.text,
    [
      'Hello bold world caf\u00e9.',
      '\u4e2d\u6587 and \u20ac euro.',
      'visible again\ttabbed',
      '| Name | Score |',
      '| --- | --- |',
      '| Alice | 9 |',
      'After table.',
      'link text',
    ].join('\n')
  );
  assert.doesNotMatch(part.text, /Secret title|Arial|hidden words|HYPERLINK|89504e47/);
  assert.ok(part.notes.some((note) => note.includes('hidden')));
});
