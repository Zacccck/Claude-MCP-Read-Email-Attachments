import { chmodSync, mkdirSync, mkdtempSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { APP_NAME } from '../config.js';
import { oneLine } from '../text.js';

// Every attachment that is read is also kept as the original file for a day, so that
// Claude can copy it somewhere or work on it with other tools.

const DAY = 24 * 60 * 60 * 1000;
const WINDOWS_NAMES = /^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i;

/** The name of the sender's file, as a name that every system accepts. */
export function safeFileName(name) {
  let clean = oneLine(name, 500).replace(/[\\/:*?"<>|]+/g, '_').replace(/^\.+/, '').replace(/[. ]+$/, '').trim();
  const dot = clean.lastIndexOf('.');
  const extension = dot > 0 && clean.length - dot <= 12 ? clean.slice(dot) : '';
  clean = clean.slice(0, clean.length - extension.length).slice(0, 120) + extension;
  return WINDOWS_NAMES.test(clean) ? `_${clean}` : clean || 'attachment';
}

export function createOriginals({ folder = join(tmpdir(), APP_NAME), now = Date.now } = {}) {
  const cleanUp = () => {
    try {
      for (const name of readdirSync(folder)) {
        const item = join(folder, name);
        if (now() - statSync(item).mtimeMs > DAY) rmSync(item, { recursive: true, force: true });
      }
    } catch {
      // nothing was kept yet, or a file is still in use
    }
  };

  return {
    cleanUp,
    /** Writes the file into a folder of its own and returns the path, or '' when that is not possible. */
    keep({ name, bytes }) {
      try {
        mkdirSync(folder, { recursive: true, mode: 0o700 });
        chmodSync(folder, 0o700);
        cleanUp();
        const file = join(mkdtempSync(join(folder, 'file-')), safeFileName(name));
        writeFileSync(file, bytes, { mode: 0o600 });
        return file;
      } catch {
        return '';
      }
    },
  };
}
