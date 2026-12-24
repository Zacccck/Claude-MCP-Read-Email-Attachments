import { ParseError } from './errors.js';
import { cleanName, baseName, cutText, formatBytes, formatCount } from './text-util.js';

// Shared behaviour of archives and emails: list every file with its exact path,
// show the first few, or open the one file a path points to.

/**
 * @typedef {object} ContainerEntry
 * @property {string} name name inside the container, untrusted
 * @property {number} [size] declared size, for display only
 * @property {string} [contentType]
 * @property {() => Buffer | Promise<Buffer>} load
 * @property {boolean} [noPreview] listed, but not opened in the overview (inline pictures)
 * @property {string} [label] extra words after the size, for example 'inline picture'
 */

/** Gives each entry a unique, safe display name. */
export function assignPaths(entries) {
  const used = new Set();
  for (const entry of entries) {
    let name = cleanName(entry.name).replace(/^\/+/, '') || 'unnamed';
    if (used.has(name.toLowerCase())) {
      const dot = name.lastIndexOf('.');
      const slash = name.lastIndexOf('/');
      const [stem, ext] = dot > slash + 1 ? [name.slice(0, dot), name.slice(dot)] : [name, ''];
      let number = 2;
      while (used.has(`${stem} (${number})${ext}`.toLowerCase())) number += 1;
      name = `${stem} (${number})${ext}`;
    }
    used.add(name.toLowerCase());
    entry.displayName = name;
  }
  return entries;
}

export function joinPath(base, name) {
  return base ? `${base}!/${name}` : name;
}

function findEntry(entries, wanted) {
  const exact = entries.find((entry) => entry.displayName === wanted);
  if (exact) return exact;
  const loose = String(wanted).replace(/^\.?\/+/, '').toLowerCase();
  const matches = entries.filter((entry) => entry.displayName.toLowerCase() === loose);
  return matches.length === 1 ? matches[0] : null;
}

/** True while the job may still unpack more bytes. */
function budgetLeft(ctx) {
  try {
    ctx.takeExpanded(0);
    return true;
  } catch {
    return false;
  }
}

/**
 * Opens the selected entry in full. Entries must already have display names.
 */
export async function openSelected({ input, ctx, entries }) {
  const [wanted, ...rest] = input.select;
  const entry = findEntry(entries, wanted);
  if (!entry) throw new ParseError('not_found', 'There is no file at that path inside this attachment.');
  const bytes = await entry.load();
  return ctx.nested(
    {
      bytes,
      filename: baseName(entry.displayName),
      contentType: entry.contentType ?? '',
      path: joinPath(input.path, entry.displayName),
      select: rest,
      depth: input.depth + 1,
    },
    { askedFor: true }
  );
}

/**
 * Overview: the list of files, then the first few of them, each shortened.
 * @returns {Promise<{ text: string, entries: Array<{ path: string, bytes: number | null, read: boolean }> }>}
 */
export async function renderOverview({ input, ctx, entries, title = 'Files' }) {
  const limits = ctx.limits;
  const listed = entries.slice(0, limits.maxEntriesListed);
  const lines = [`${title} (${formatCount(entries.length)}):`];
  for (const [index, entry] of listed.entries()) {
    const extra = entry.label ? `, ${entry.label}` : '';
    const size = Number.isFinite(entry.size) && entry.size >= 0 ? formatBytes(entry.size) : 'size unknown';
    lines.push(`${index + 1}. ${joinPath(input.path, entry.displayName)} (${size}${extra})`);
  }
  if (entries.length > listed.length) {
    lines.push(`\u2026 and ${formatCount(entries.length - listed.length)} more files that are not listed.`);
    ctx.note(`Only the first ${formatCount(listed.length)} files are listed.`);
  }

  const meta = listed.map((entry) => ({
    path: joinPath(input.path, entry.displayName),
    bytes: Number.isFinite(entry.size) ? entry.size : null,
    read: false,
  }));

  const previews = [];
  let opened = 0;
  let stoppedEarly = '';
  const reserveMs = Math.min(15_000, limits.timeoutMs * 0.15);
  for (const [index, entry] of entries.entries()) {
    if (opened >= limits.maxEntriesParsed) break;
    if (entry.noPreview) continue;
    if (ctx.timeLeftMs() < reserveMs) {
      stoppedEarly = 'time';
      break;
    }
    if (!budgetLeft(ctx)) {
      stoppedEarly = 'budget';
      break;
    }
    opened += 1;
    const fullPath = joinPath(input.path, entry.displayName);
    let part;
    try {
      const bytes = await entry.load();
      part = await ctx.nested({
        bytes,
        filename: baseName(entry.displayName),
        contentType: entry.contentType ?? '',
        path: fullPath,
        select: [],
        depth: input.depth + 1,
      });
    } catch (error) {
      if (error instanceof ParseError && error.code === 'timeout') {
        stoppedEarly = 'time';
        break;
      }
      ctx.fault(error);
      const message = error instanceof ParseError ? error.message : 'the file seems to be damaged.';
      part = { kind: 'unreadable', text: `(Could not be read: ${message})`, failed: error?.code ?? 'corrupt' };
    }
    if (part.failed === 'timeout') {
      stoppedEarly = 'time';
      break;
    }
    meta[index].read = !part.failed;
    const { text, cut } = cutText(part.text ?? '', limits.maxEntryPreviewChars);
    const block = [`===== ${fullPath} =====`, text];
    if (cut) {
      block.push(
        `[Only the first ${formatCount(limits.maxEntryPreviewChars)} characters are shown. To read all of it, pass the path "${fullPath}".]`
      );
    }
    previews.push(block.join('\n'));
  }

  const previewable = entries.filter((entry) => !entry.noPreview).length;
  if (stoppedEarly === 'time') {
    ctx.note('Reading stopped early to stay within the time limit; the files not shown can be read one at a time by path.');
  } else if (stoppedEarly === 'budget') {
    ctx.note('Reading stopped early because the files unpack to too much data; the files not shown can be read one at a time by path.');
  } else if (previewable > opened) {
    ctx.note(`Only the first ${formatCount(opened)} files are shown; the others can be read one at a time by path.`);
  }

  const howTo = entries.length ? '\nTo read one file in full, pass its path exactly as listed above.' : '';
  const text = [lines.join('\n') + howTo, ...previews].join('\n\n');
  return { text, entries: meta };
}
