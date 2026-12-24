import { realpathSync, statSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { basename, relative, resolve, sep, isAbsolute } from 'node:path';
import { withHome } from '../config.js';
import { UserError } from '../errors.js';
import { formatSize } from '../text.js';
import { typeOfFile } from './types.js';

// Files from this computer that go out with an email. A text in some email could try to
// talk Claude into sending a private file, so hidden places are closed: keys, passwords
// and sign-ins of programs live there, and people do not keep documents in them.

const isInside = (folder, file) => {
  const way = relative(folder, file);
  return way === '' || (!way.startsWith('..') && !isAbsolute(way));
};

const SECRET_PLACES = /[\\/](Library[\\/](Keychains|Cookies)|AppData[\\/]\w+[\\/]Microsoft[\\/](Credentials|Crypto|Protect|Vault))[\\/]/i;

const isHidden = (file) => {
  const home = homedir();
  const parts = (isInside(home, file) ? relative(home, file) : file).split(sep);
  return SECRET_PLACES.test(file) || parts.some((part) => /^\.[^.]/.test(part));
};

const real = (path) => {
  try {
    return realpathSync.native(path);
  } catch {
    return null;
  }
};

/** Finds the file a person or Claude named, following links, or says why it cannot be used. */
export function checkOutgoingFile(given, { sendFolders, dataFolder }) {
  const asked = resolve(withHome(String(given ?? '').trim().replace(/^(["'])(.*)\1$/, '$2')));
  const file = String(given).includes('\0') ? null : real(asked);
  if (!file) throw new UserError('no_file', `This file was not found: ${asked}`);
  const facts = statSync(file);
  if (!facts.isFile()) throw new UserError('no_file', `This is not a file: ${asked}`);
  if (facts.size === 0) throw new UserError('empty_file', `This file is empty: ${asked}`);

  if (isInside(real(dataFolder) ?? dataFolder, file)) {
    throw new UserError('private_file', 'The sign-in of this extension cannot be sent by email.');
  }
  if (sendFolders.length) {
    if (!sendFolders.some((folder) => isInside(real(folder) ?? folder, file))) {
      throw new UserError('other_folder', `The settings of this extension allow files from these folders only: ${sendFolders.join(', ')}. This one is somewhere else: ${asked}`);
    }
  } else if (isHidden(file)) {
    throw new UserError(
      'hidden_file',
      `This file is in a hidden place, where programs keep passwords and keys, so it is not attached: ${asked}. If it is really meant to be sent, copy it to a normal folder first.`
    );
  }
  return { path: file, name: basename(asked), size: facts.size };
}

/** Reads all files, or none. */
export async function loadOutgoingFiles(paths, config) {
  const files = paths.map((path) => checkOutgoingFile(path, config));
  const total = files.reduce((sum, file) => sum + file.size, 0);
  if (total > config.maxSendBytes) {
    throw new UserError(
      'too_large',
      `The files have ${formatSize(total)} together. The limit is ${formatSize(config.maxSendBytes)}, because most mailboxes refuse larger emails. Nothing was sent.`
    );
  }
  return Promise.all(
    files.map(async ({ path, name }) => {
      try {
        return { name, contentType: typeOfFile(name), bytes: await readFile(path) };
      } catch {
        throw new UserError('no_access', `This file could not be read: ${path}. On a Mac, Claude may need permission for this folder: System Settings > Privacy & Security > Files and Folders.`);
      }
    })
  );
}
