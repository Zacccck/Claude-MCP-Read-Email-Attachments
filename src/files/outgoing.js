import { realpathSync, statSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { basename, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { withHome } from '../config.js';
import { UserError } from '../errors.js';
import { formatSize } from '../text.js';
import { typeOfFile } from './types.js';

// Files from this computer that go out with an email. A text in some email could try to
// talk Claude into sending a private file, so some places are closed: hidden folders, and
// the folders where programs keep their own data, like passwords, keys and messages.

const isInside = (folder, file) => {
  const way = relative(folder, file);
  return way === '' || (!way.startsWith('..') && !isAbsolute(way));
};

/** Seen from the folder of a person: Mac, Windows, and programs from the store of Ubuntu. */
const DATA_OF_PROGRAMS = /^\/?(Library|AppData|snap|[a-z]:\/ProgramData)\//i;
/** What people keep in there all the same: their cloud drives, temporary files, and files that Claude has made. */
const OPEN_IN_THERE = [
  /^Library\/(Mobile Documents|CloudStorage)\//i,
  /^AppData\/Local\/(Packages\/[^/]+\/LocalCache\/Local\/)?Temp\//i,
  /^(Library\/Application Support|AppData\/(Roaming|Local\/Packages\/[^/]+\/LocalCache\/Roaming))\/Claude[^/]*\/local-agent-mode-sessions\//i,
];
/** Closed even when somebody has chosen the folder around it in the settings. */
const PASSWORDS = [
  /\/Library\/(Keychains|Cookies|Mail|Messages|Safari)\//i,
  /\/AppData\/\w+\/Microsoft\/(Credentials|Crypto|Protect|Vault)\//i,
  // Browsers: saved passwords and sign-ins to websites
  /\/(Application Support|(AppData|LocalCache)\/\w+)\/((Google\/Chrome|Chromium|Microsoft[ /]Edge)( [^/]+)?|BraveSoftware|Mozilla|Firefox|Vivaldi|Arc|Opera Software|com\.operasoftware[^/]*)\//i,
  // The settings of Claude can hold keys for other programs.
  /\/Claude\/(claude_desktop_config\.json$|config\.json$|Claude Extensions Settings\/)/i,
];

const withSlashes = (path) => path.split(sep).join('/');

/** Whether programs keep their own data there, in the home folder of this person or of somebody else. */
function isDataOfPrograms(path, home) {
  const seen = isInside(home, path) ? withSlashes(relative(home, path)) : withSlashes(path).replace(/^.*\/(Users|home)\/[^/]+\//i, '');
  const nested = seen.replace(/^.*\/(Users|home)\/[^/]+\//i, ''); // a copy of a home folder, in a backup for example
  return [seen, nested].some((place) => DATA_OF_PROGRAMS.test(place) && !OPEN_IN_THERE.some((open) => open.test(place)));
}

/** Seen from `base`: a closed place that the person has chosen in the settings is open. */
function isPrivate(file, base, home) {
  const parts = (isInside(base, file) ? relative(base, file) : file).split(sep);
  if (parts.some((part) => /^\.[^.]/.test(part))) return true;
  if (isDataOfPrograms(file, home) && !isDataOfPrograms(join(base, 'x'), home)) return true;
  return PASSWORDS.some((place) => place.test(withSlashes(file)) && !place.test(`${withSlashes(base)}/`));
}

/**
 * \\server\share: Windows signs in to such a server as soon as a program looks for the file.
 * With a server that somebody named in an email, that would give away more than a file.
 */
export const isOnServer = (path, platform = process.platform) => platform === 'win32' && /^[\\/]{2}/.test(path);

const real = (path) => {
  try {
    return realpathSync.native(path);
  } catch {
    return null;
  }
};

/** Finds the file a person or Claude named, following links, or says why it cannot be used. */
export function checkOutgoingFile(given, { sendFolders, dataFolder, home = homedir() }) {
  const asked = resolve(withHome(String(given ?? '').trim().replace(/^(["'])(.*)\1$/, '$2')));
  if (isOnServer(asked) && !sendFolders.some((folder) => isInside(folder, asked))) {
    throw new UserError('on_server', `This file is on a server in the network, so it is not attached: ${asked}. Copy it to this computer first, or put its folder into the setting "Folders for files you send".`);
  }
  const file = String(given).includes('\0') ? null : real(asked);
  if (!file) throw new UserError('no_file', `This file was not found: ${asked}`);
  const facts = statSync(file);
  if (!facts.isFile()) throw new UserError('no_file', `This is not a file: ${asked}`);
  if (facts.size === 0) throw new UserError('empty_file', `This file is empty: ${asked}`);

  if (isInside(real(dataFolder) ?? dataFolder, file)) {
    throw new UserError('private_file', 'The sign-in of this extension cannot be sent by email.');
  }
  const ownFolder = real(home) ?? home;
  const chosen = sendFolders.length ? sendFolders.map((folder) => real(folder) ?? folder).filter((folder) => isInside(folder, file)) : [ownFolder];
  if (!chosen.length) {
    throw new UserError('other_folder', `The settings of this extension allow files from these folders only: ${sendFolders.join(', ')}. This one is somewhere else: ${asked}`);
  }
  if (chosen.every((folder) => isPrivate(file, folder, ownFolder))) {
    throw new UserError(
      'hidden_file',
      `This file is in a hidden place, or in one where programs keep their own data, such as passwords and keys, so it is not attached: ${asked}. If it is really meant to be sent, copy it to a normal folder first.`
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
