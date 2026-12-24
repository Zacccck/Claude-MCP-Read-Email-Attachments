import { parentPort, workerData } from 'node:worker_threads';
import { parseAttachment } from '../parse/dispatch.js';
import { ParseError, faultPlace } from '../parse/errors.js';

// Reads one file in a thread of its own and ends. Whatever a strange file does to the
// reader, the sign-in and the connection to Claude live in another thread.

Error.stackTraceLimit = 40; // deep enough to reach our own file from inside a library

const OUT_OF_MEMORY = /out of memory|\bOOM\b|allocation failed|maximum memory size|Cannot enlarge memory/i;

async function answer() {
  try {
    const { kind, text, notes, images, faults } = await parseAttachment(workerData);
    return { ok: true, kind, text, notes, images, faults };
  } catch (error) {
    if (error instanceof ParseError) return { ok: false, code: error.code, message: error.message };
    if (OUT_OF_MEMORY.test(String(error?.message))) return { ok: false, code: 'memory' };
    return { ok: false, code: 'corrupt', faults: [faultPlace(error)] };
  }
}

parentPort.postMessage(await answer());
