import { accessSync, constants, mkdirSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { delimiter, join, resolve } from 'node:path';

// All settings in one place. A missing or odd setting never stops the program from
// starting: the tools have to be there so that Claude can explain what to do.

export const APP_NAME = 'm365-attachment-reader-mcp-local';
export const REPO_URL = 'https://github.com/Zacccck/Claude-MCP-Read-Email-Attachments';

/**
 * ID of a shared Microsoft app, for people who have none of their own. Empty: there is
 * no shared app, so everyone uses their own ID (docs/get-your-id.md).
 */
export const SHARED_CLIENT_ID = '';

const MB = 1024 * 1024;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const TENANT_WORDS = new Set(['common', 'organizations', 'consumers']);
const TENANT_DOMAIN = /^(?=.{4,253}$)([a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,}$/i;

export const isClientId = (value) => GUID.test(String(value ?? '').trim());

/** The tenant in the form Microsoft wants it, or '' if it cannot be one. */
export function cleanTenant(value) {
  const text = String(value ?? '').trim().toLowerCase();
  return TENANT_WORDS.has(text) || GUID.test(text) || TENANT_DOMAIN.test(text) ? text : '';
}

/** Claude Desktop passes a setting that was left empty as the text "${user_config.…}". */
export function setting(value) {
  const text = String(value ?? '').trim().replace(/^"(.*)"$/, '$1').trim();
  return text.includes('${') ? '' : text;
}

/** `~/Desktop` -> the real folder. */
export const withHome = (path) => (/^~(?=$|[\\/])/.test(path) ? homedir() + path.slice(1) : path);

const YES = ['true', '1', 'yes', 'y', 'on'];
const NO = ['false', '0', 'no', 'n', 'off'];

/** The one folder this program writes to. Its name is the same since the first version, so sign-ins survive updates. */
function openDataFolder(chosen, env, programFolder) {
  const candidates = [
    chosen && resolve(withHome(chosen)),
    process.platform === 'win32' ? join(env.LOCALAPPDATA || homedir(), APP_NAME) : join(homedir(), `.${APP_NAME}`),
    join(programFolder, `.${APP_NAME}`),
  ].filter(Boolean);
  for (const folder of candidates) {
    try {
      mkdirSync(folder, { recursive: true, mode: 0o700 });
      accessSync(folder, constants.W_OK);
      return folder;
    } catch {
      // nothing can be written there, try the next one
    }
  }
  throw new Error('No folder could be created for the sign-in. Set M365_MCP_DATA_DIR to a folder that can be written to.');
}

/** What stands in a `.env` file next to the program, for people who start it by hand. */
function readEnvFile(folder) {
  const found = {};
  try {
    for (const line of readFileSync(join(folder, '.env'), 'utf8').split(/\r?\n/)) {
      const match = /^\s*(?:export\s+)?([A-Z][A-Z0-9_]*)\s*=\s*(.*?)\s*$/.exec(line);
      if (match) found[match[1]] = match[2].replace(/^(["'])(.*)\1$/, '$2');
    }
  } catch {
    // there is no such file, which is normal
  }
  return found;
}

export function loadConfig({ env = process.env, programFolder }) {
  const fromFile = readEnvFile(programFolder);
  const get = (name) => setting(env[name]) || setting(fromFile[name]);
  const problems = [];

  const givenId = get('M365_CLIENT_ID');
  let clientId = '';
  if (isClientId(givenId)) clientId = givenId.toLowerCase();
  else if (givenId && givenId !== 'YOUR_APPLICATION_CLIENT_ID') {
    problems.push('The app ID in the settings is not complete. It has 36 characters and looks like 1a2b3c4d-1234-1234-1234-1a2b3c4d5e6f.');
  }

  const tenant = cleanTenant(get('M365_TENANT_ID') || 'common') || 'common';
  if (tenant === 'common' && !['', 'common'].includes(get('M365_TENANT_ID').toLowerCase())) {
    problems.push('The tenant in the settings is not valid, so "common" is used. Most people leave this setting as it is.');
  }

  /** A word that is neither yes nor no counts as `ifUnclear`, and health_check says so. */
  function flag(name, { ifEmpty, ifUnclear }) {
    const text = get(name).toLowerCase();
    if (!text) return ifEmpty;
    if (YES.includes(text)) return true;
    if (NO.includes(text)) return false;
    problems.push(`The setting ${name} has to be true or false, so "${ifUnclear}" is used.`);
    return ifUnclear;
  }

  const maxTotal = Number(get('M365_SEND_MAX_BYTES'));
  const method = get('M365_SIGN_IN').toLowerCase();

  return Object.freeze({
    clientId,
    /** True when the ID comes from the settings, so it cannot be replaced in a chat. */
    clientIdIsFixed: Boolean(clientId),
    tenant,
    readOnly: flag('M365_READ_ONLY', { ifEmpty: false, ifUnclear: true }),
    openBrowser: flag('M365_AUTO_OPEN_BROWSER', { ifEmpty: true, ifUnclear: true }),
    signInMethod: ['browser', 'code'].includes(method) ? method : 'auto',
    /** Files may only be attached from these folders. Empty: from anywhere except private places. */
    sendFolders: get('M365_SEND_ALLOWED_DIRS')
      .split(delimiter)
      .map(setting)
      .filter(Boolean)
      .map((folder) => resolve(withHome(folder))),
    maxSendBytes: Number.isFinite(maxTotal) && maxTotal > 0 ? Math.min(maxTotal, 150 * MB) : 25 * MB,
    dataFolder: openDataFolder(get('M365_MCP_DATA_DIR'), env, programFolder),
    problems,
  });
}
