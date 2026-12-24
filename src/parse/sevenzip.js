import fs from 'node:fs';
import { createRequire } from 'node:module';
import SevenZip from '7z-wasm';
import { ParseError } from './errors.js';

// 7-Zip compiled to WebAssembly, run fully in memory (its own in-memory file system,
// never the real one). Every byte it writes out is counted and capped while it is
// being written, so a bomb is stopped in the middle of unpacking.

let compiled = null;
function compiledModule() {
  if (!compiled) {
    const packages = createRequire(import.meta.url);
    const file = packages.resolve('7z-wasm/7zz.wasm');
    compiled = WebAssembly.compile(fs.readFileSync(file));
  }
  return compiled;
}

const ENOSPC = 51;

export class SevenZipSession {
  static async create(ctx) {
    const session = new SevenZipSession(ctx);
    const wasm = await compiledModule();
    session.module = await SevenZip({
      print: (line) => session.output.push(line),
      printErr: (line) => session.output.push(line),
      stdin: () => null,
      instantiateWasm(imports, done) {
        WebAssembly.instantiate(wasm, imports).then((instance) => done(instance));
        return {};
      },
    });
    session.hookWrites();
    session.module.FS.mkdir('/in');
    session.module.FS.mkdir('/out');
    return session;
  }

  constructor(ctx) {
    this.ctx = ctx;
    this.output = [];
    this.capture = null;
    this.runs = 0;
  }

  hookWrites() {
    const FS = this.module.FS;
    const write = FS.write;
    FS.write = (stream, buffer, offset, length, position, canOwn) => {
      const capture = this.capture;
      if (capture) {
        const where = stream.path ?? FS.getPath(stream.node);
        if (where.startsWith('/out/')) {
          try {
            capture.written += length;
            if (capture.written > capture.maxBytes) {
              throw new ParseError('too_large', 'A file inside is too large to be opened.');
            }
            if (capture.count) this.ctx.takeExpanded(length);
            this.ctx.checkTime();
          } catch (error) {
            capture.error ??= error;
            // A full disk makes 7-Zip stop this file and return cleanly.
            throw new FS.ErrnoError(ENOSPC);
          }
        }
      }
      return write(stream, buffer, offset, length, position, canOwn);
    };
  }

  writeInput(name, bytes) {
    this.module.FS.writeFile('/in/' + name, bytes);
    return '/in/' + name;
  }

  run(args) {
    this.output = [];
    const saved = process.exitCode;
    let code;
    try {
      code = this.module.callMain(args);
    } catch (error) {
      if (error instanceof ParseError) throw error;
      throw new ParseError('corrupt', 'This archive seems to be damaged and could not be opened.');
    } finally {
      // The WebAssembly runtime sets the process exit code after every run.
      process.exitCode = saved;
    }
    return { code: code ?? 0, output: this.output };
  }

  /**
   * @returns {{ type: string, entries: Array<{ path: string, size: number, folder: boolean, encrypted: boolean, link: boolean }> }}
   */
  list(archive, password) {
    this.ctx.checkTime();
    const { code, output } = this.run(['l', '-slt', '-bd', '-sccUTF-8', '-p' + (password ?? ''), '--', archive]);
    const text = output.join('\n');
    if (/Can not open encrypted archive|Wrong password/i.test(text)) {
      if (password) throw new ParseError('wrong_password', 'The password is wrong.');
      throw encryptedError();
    }
    if (code >= 2 && !/^-{10}$/m.test(text)) {
      throw new ParseError('corrupt', 'This archive seems to be damaged and could not be opened.');
    }
    let type = '';
    const entries = [];
    let current = null;
    let inEntries = false;
    for (const line of output) {
      if (/^-{10}$/.test(line)) {
        inEntries = true;
        continue;
      }
      const match = /^([A-Za-z ]+?) = (.*)$/.exec(line);
      if (!inEntries) {
        if (match && match[1] === 'Type') type = match[2].toLowerCase();
        continue;
      }
      if (!match) {
        current = null;
        continue;
      }
      if (match[1] === 'Path') {
        current = { path: match[2], size: NaN, folder: false, encrypted: false, link: false, ordinal: 0 };
        entries.push(current);
      } else if (current) {
        if (match[1] === 'Size') current.size = match[2] === '' ? NaN : Number(match[2]);
        else if (match[1] === 'Folder') current.folder = match[2] === '+';
        else if (match[1] === 'Encrypted') current.encrypted = match[2] === '+';
        else if (match[1] === 'Attributes') current.folder ||= /^D/.test(match[2]);
        else if ((match[1] === 'Symbolic Link' || match[1] === 'Hard Link') && match[2]) current.link = true;
      }
    }
    // Same path more than once: remember which one each entry is.
    const seen = new Map();
    for (const entry of entries) {
      const ordinal = seen.get(entry.path) ?? 0;
      entry.ordinal = ordinal;
      seen.set(entry.path, ordinal + 1);
    }
    return { type, entries };
  }

  /** Unpacks one entry into memory. */
  extract(archive, entry, password, { maxBytes, count = true }) {
    this.ctx.checkTime();
    const dir = `/out/${(this.runs += 1)}`;
    this.module.FS.mkdir(dir);
    this.capture = { written: 0, maxBytes, count, error: null };
    let result;
    try {
      result = this.run(['x', '-y', '-bd', '-spd', '-aou', '-sccUTF-8', '-p' + (password ?? ''), '-o' + dir, '--', archive, entry.path]);
    } finally {
      const capture = this.capture;
      this.capture = null;
      if (capture.error) {
        this.removeTree(dir);
        throw capture.error;
      }
    }
    const text = result.output.join('\n');
    const files = this.walk(dir);
    if (/Wrong password/i.test(text)) {
      this.removeTree(dir);
      if (password) throw new ParseError('wrong_password', 'The password is wrong.');
      throw encryptedError();
    }
    const file = files[entry.ordinal] ?? files[0];
    if (!file) {
      this.removeTree(dir);
      throw new ParseError('corrupt', 'This file inside the archive seems to be damaged.');
    }
    const data = this.module.FS.readFile(file);
    this.removeTree(dir);
    if (result.code >= 2 && /Data Error|CRC Failed|Unexpected end/i.test(text)) {
      throw new ParseError('corrupt', 'This file inside the archive seems to be damaged.');
    }
    return Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  }

  walk(dir) {
    const FS = this.module.FS;
    const files = [];
    const stack = [dir];
    while (stack.length) {
      const current = stack.pop();
      for (const name of FS.readdir(current)) {
        if (name === '.' || name === '..') continue;
        const full = current + '/' + name;
        const stat = FS.lstat(full);
        if (FS.isDir(stat.mode)) stack.push(full);
        else if (FS.isFile(stat.mode)) files.push(full);
      }
    }
    return files;
  }

  removeTree(dir) {
    const FS = this.module.FS;
    try {
      for (const file of this.walk(dir)) FS.unlink(file);
    } catch {
      // memory is freed with the session anyway
    }
  }
}

export function encryptedError() {
  return new ParseError(
    'encrypted',
    'This archive is protected with a password. It can be opened by passing the password with the password option.'
  );
}
