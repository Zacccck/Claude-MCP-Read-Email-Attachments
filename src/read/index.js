import { Worker } from 'node:worker_threads';
import { ParseError } from '../parse/errors.js';
import { LIMITS } from '../parse/limits.js';

// Runs every reading job in a fresh thread that is thrown away afterwards, with a limit
// for its time and memory. Two at a time: the rest waits, so a slow computer stays usable.

const AT_ONCE = 2;
const GRACE_MS = 3_000;

const MESSAGES = {
  timeout: 'This file took too long to read, so reading was stopped.',
  memory: 'This file needs more memory to read than this extension allows, so reading was stopped.',
  corrupt: 'This file could not be read. It may be damaged.',
  aborted: 'Reading this file was cancelled.',
};
const failure = (code, faults = []) => Object.assign(new ParseError(code, MESSAGES[code]), { faults });

/** @param {{ workerFile?: URL, limits?: typeof LIMITS }} [settings] */
export function createReader({ workerFile = new URL('./worker.js', import.meta.url), limits = LIMITS } = {}) {
  let running = 0;
  const waiting = [];

  function run({ bytes, filename = '', contentType = '', options = {} }, signal) {
    return new Promise((resolve, reject) => {
      if (signal?.aborted) {
        reject(failure('aborted'));
        return;
      }
      const worker = new Worker(workerFile, {
        workerData: { bytes, filename, contentType, options, limits },
        env: {},
        execArgv: [], // options of the main program are not meant for the reader
        stdout: true, // a library that prints must never disturb the talk with Claude
        stderr: true,
        resourceLimits: { maxOldGenerationSizeMb: limits.heapMb },
      });
      worker.stdout.resume();
      worker.stderr.resume();

      const settle = (error, value) => {
        clearTimeout(timer);
        signal?.removeEventListener('abort', onAbort);
        worker.removeAllListeners('exit');
        worker.on('error', () => {});
        void worker.terminate();
        if (error) reject(error);
        else resolve(value);
      };
      const onAbort = () => settle(failure('aborted'));
      const timer = setTimeout(() => settle(failure('timeout')), limits.timeoutMs + GRACE_MS);
      signal?.addEventListener('abort', onAbort, { once: true });

      worker.once('message', (answer) => {
        if (answer.ok) {
          const images = answer.images.map((image) => ({ ...image, data: Buffer.from(image.data) }));
          settle(null, { ...answer, images });
        } else if (answer.message) settle(Object.assign(new ParseError(answer.code, answer.message), { faults: [] }));
        else settle(failure(answer.code, answer.faults));
      });
      worker.once('error', (error) => settle(failure(error?.code === 'ERR_WORKER_OUT_OF_MEMORY' ? 'memory' : 'corrupt', [])));
      worker.once('exit', () => settle(failure('corrupt')));
    });
  }

  /**
   * Reads one file.
   * @param {{ bytes: Uint8Array, filename?: string, contentType?: string, options?: object }} job
   * @param {{ signal?: AbortSignal }} [how]
   * @returns {Promise<{ kind: string, text: string, notes: string[], images: Array<{ mimeType: string, data: Buffer, label: string }>, faults: object[] }>}
   */
  return async function read(job, { signal } = {}) {
    if (running < AT_ONCE) running += 1;
    else await new Promise((resolve) => waiting.push(resolve)); // takes over the place of a finished job
    try {
      return await run(job, signal);
    } finally {
      const next = waiting.shift();
      if (next) next();
      else running -= 1;
    }
  };
}
