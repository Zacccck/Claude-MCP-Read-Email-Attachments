import { appendFileSync, existsSync, readFileSync, renameSync, rmSync, statSync } from 'node:fs';
import { join } from 'node:path';

// A small diary for finding faults. People paste it into public bug reports, so nothing
// from a mailbox may ever get in: no address, subject, file name, ID, link or token, and
// no text of an error message either. Only the fields below, and only short codes in them.

const FIELDS = {
  tool: /^[a-z_]{1,40}$/,
  code: /^[A-Za-z0-9_./-]{1,60}$/,
  kind: /^[a-z0-9.-]{1,30}$/i,
  method: /^[a-z]{1,10}$/,
  ms: 'number',
  kb: 'number',
  line: 'number',
  status: 'number',
};
const MAX_BYTES = 256 * 1024;

export function createLog({ folder, now = () => new Date() }) {
  const file = join(folder, 'log.txt');
  try {
    // The log of versions before 0.3.0 could hold addresses and links.
    rmSync(join(folder, 'debug.log'), { force: true });
  } catch {
    // an old log that cannot be removed is no reason to stop
  }

  function log(event, fields = {}) {
    const parts = [];
    for (const [name, value] of Object.entries(fields)) {
      const rule = FIELDS[name];
      if (rule === 'number' && Number.isFinite(value)) parts.push(`${name}=${Math.round(value)}`);
      else if (rule instanceof RegExp && typeof value === 'string' && rule.test(value)) parts.push(`${name}=${value}`);
    }
    try {
      if (existsSync(file) && statSync(file).size > MAX_BYTES) renameSync(file, join(folder, 'log.old.txt'));
      appendFileSync(file, `${now().toISOString()} ${event}${parts.length ? ' ' + parts.join(' ') : ''}\n`, { mode: 0o600 });
    } catch {
      // a full disk must not stop the program
    }
  }

  /** The last steps that went wrong. health_check shows them, so that nobody has to look for the file. */
  log.problems = (count = 5) => {
    try {
      return readFileSync(file, 'utf8').split('\n').filter((line) => / code=(?!ok\b)/.test(line)).slice(-count);
    } catch {
      return [];
    }
  };
  return log;
}

/** A short code for an error, without its message. */
export const errorCode = (error) => {
  const code = String(error?.errorCode ?? error?.code ?? error?.name ?? 'error');
  return FIELDS.code.test(code) ? code : 'error';
};
