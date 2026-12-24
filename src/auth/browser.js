import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';

const MICROSOFT = /(^|\.)(microsoft\.com|microsoftonline\.com|live\.com)$/;

export function isMicrosoftLink(link) {
  try {
    const { protocol, hostname, username, password } = new URL(link);
    return protocol === 'https:' && !username && !password && MICROSOFT.test(hostname);
  } catch {
    return false;
  }
}

/** Whether a browser on this very computer can be used. The sign-in page has to come back to this program. */
export function hasBrowser({ env = process.env, platform = process.platform, inContainer = existsSync('/.dockerenv') } = {}) {
  if (inContainer || env.SSH_CONNECTION) return false;
  return platform === 'darwin' || platform === 'win32' || Boolean(env.DISPLAY || env.WAYLAND_DISPLAY);
}

// No shell is involved, so the "&" signs in a long link do no harm.
const OPENERS = {
  darwin: (link) => ['open', [link]],
  win32: (link) => ['rundll32.exe', ['url.dll,FileProtocolHandler', link]],
  linux: (link) => ['xdg-open', [link]],
};

/** Opens a Microsoft page in the person's browser. Answers whether that worked. */
export function openLink(link, { platform = process.platform, start = spawn } = {}) {
  if (!isMicrosoftLink(link)) return Promise.resolve(false);
  const [command, args] = (OPENERS[platform] ?? OPENERS.linux)(link);
  return new Promise((resolve) => {
    try {
      const child = start(command, args, { stdio: 'ignore', detached: platform !== 'win32', windowsHide: true });
      child.once('error', () => resolve(false));
      child.once('spawn', () => {
        child.unref();
        resolve(true);
      });
    } catch {
      resolve(false);
    }
  });
}
