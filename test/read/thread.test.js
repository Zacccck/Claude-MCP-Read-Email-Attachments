import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { LIMITS } from '../../src/parse/limits.js';
import { createReader } from '../../src/read/index.js';
import { seconds } from '../support/seconds.js';

const workerFile = new URL('../support/workers/misbehaves.js', import.meta.url);
const limits = { ...LIMITS, timeoutMs: 500, heapMb: 64 };
const read = createReader({ workerFile, limits });
const job = (filename) => ({ bytes: Buffer.from('x'), filename });

test('a file that never ends is stopped', async () => {
  await assert.rejects(read(job('forever')), { code: 'timeout' });
});

test('a file that eats the memory is stopped, and the extension goes on', async () => {
  const patient = createReader({ workerFile, limits: { ...limits, timeoutMs: 20_000 } });
  await assert.rejects(patient(job('memory')), { code: 'memory' });
  assert.equal((await read(job('fine'))).text, 'fine 0'); // and it sees no environment variables
});

test('a reader that breaks gives a plain answer', async () => {
  for (const name of ['exit', 'throws']) {
    const error = await read(job(name)).then(() => null, (reason) => reason);
    assert.equal(error.code, 'corrupt', name);
    assert.doesNotMatch(error.message, /Salary/);
  }
});

test('Claude can give up', async () => {
  const early = new AbortController();
  early.abort();
  await assert.rejects(read(job('fine'), { signal: early.signal }), { code: 'aborted' });
  const later = new AbortController();
  setTimeout(() => later.abort(), 100);
  const startedAt = Date.now();
  await assert.rejects(read(job('forever'), { signal: later.signal }), { code: 'aborted' });
  assert.ok(Date.now() - startedAt < seconds(2));
});

test('many files at once wait for their turn', async () => {
  const answers = await Promise.all(Array.from({ length: 7 }, (_, index) => (index === 2 ? read(job('exit')).catch((error) => error.code) : read(job(`file${index}`)).then((answer) => answer.text))));
  assert.deepEqual(answers, ['file0 0', 'file1 0', 'corrupt', 'file3 0', 'file4 0', 'file5 0', 'file6 0']);
});

test('what a library prints never reaches Claude', () => {
  const script = `import { createReader } from ${JSON.stringify(new URL('../../src/read/index.js', import.meta.url).href)};
    const read = createReader({ workerFile: new URL(${JSON.stringify(workerFile.href)}) });
    const { text } = await read({ bytes: Buffer.from('x'), filename: 'prints' });
    process.stdout.write('[' + text + ']');`;
  const { stdout, stderr } = spawnSync(process.execPath, ['--input-type=module', '-e', script], { encoding: 'utf8' });
  assert.equal(stdout, '[prints 0]');
  assert.equal(stderr, '');
});
