import { REPO_URL } from './config.js';

// Extensions that were installed from a file are not updated by Claude. When the person
// asks, this looks up the newest version. Nothing about the person is sent.

const LATEST = REPO_URL.replace('https://github.com/', 'https://api.github.com/repos/') + '/releases/latest';

const numbers = (version) => String(version).replace(/^v/, '').split('.').map(Number);

export function isNewer(candidate, current) {
  const [a, b] = [numbers(candidate), numbers(current)];
  if (a.length !== 3 || a.some(Number.isNaN)) return false;
  const at = a.findIndex((value, index) => value !== b[index]);
  return at >= 0 && a[at] > b[at];
}

export async function describeUpdate(version, fetchImpl = (...args) => globalThis.fetch(...args)) {
  try {
    const response = await fetchImpl(LATEST, {
      headers: { accept: 'application/vnd.github+json', 'user-agent': 'outlook-attachments-extension' },
      signal: AbortSignal.timeout(10_000),
    });
    const { tag_name: tag } = await response.json();
    if (!response.ok || !tag) throw new Error('no answer');
    return isNewer(tag, version)
      ? `A newer version is available: ${tag}. To update, download the file at ${REPO_URL}/releases/latest and open it. The settings and the sign-in stay.`
      : 'This is the newest version.';
  } catch {
    return `The newest version could not be looked up. It is listed at ${REPO_URL}/releases`;
  }
}
