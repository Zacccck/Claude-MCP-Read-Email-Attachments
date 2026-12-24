import { assignPaths, openSelected, renderOverview } from './container.js';
import { htmlToText, noteHidden } from './html.js';
import { rtfToText } from './formats/rtf.js';
import { compactText } from './text-util.js';

// One output for .eml and .msg: the header lines, the body, then the attached files.

const strip = (value) => String(value ?? '').replace(/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/g, ' ').replace(/\s+/g, ' ').trim();

/** 'Name <address>' for one mailbox. */
export function formatMailbox(name, address) {
  const cleanName = strip(name);
  const cleanAddress = strip(address);
  if (cleanName && cleanAddress && cleanName.toLowerCase() !== cleanAddress.toLowerCase()) return `${cleanName} <${cleanAddress}>`;
  return cleanAddress || cleanName;
}

export function formatDate(value) {
  if (!value) return '';
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return strip(value);
  return date.toISOString().replace('T', ' ').replace(/:\d\d\.\d{3}Z$/, ' UTC');
}

/**
 * @param {object} args
 * @param {object} args.input
 * @param {object} args.ctx
 * @param {string} args.kind 'eml' or 'msg'
 * @param {{ from?: string, to?: string, cc?: string, bcc?: string, date?: string, subject?: string }} args.header
 * @param {{ text?: string, html?: string, rtf?: Buffer|string }} args.body
 * @param {import('./container.js').ContainerEntry[]} args.attachments
 */
export async function renderMessage({ input, ctx, kind, header, body, attachments }) {
  assignPaths(attachments);
  if (input.select?.length) return openSelected({ input, ctx, entries: attachments });

  const lines = [];
  for (const [label, value] of [
    ['From', header.from],
    ['To', header.to],
    ['Cc', header.cc],
    ['Bcc', header.bcc],
    ['Date', header.date],
    ['Subject', header.subject],
  ]) {
    if (value) lines.push(`${label}: ${strip(value)}`);
  }

  const bodyText = messageBody(body, ctx);
  const sections = [lines.join('\n'), bodyText || '(This message has no text.)'];

  let entries = [];
  if (attachments.length) {
    const overview = await renderOverview({ input, ctx, entries: attachments, title: 'Attached files' });
    sections.push(overview.text);
    entries = overview.entries;
  }
  return {
    kind,
    text: sections.join('\n\n'),
    meta: { subject: strip(header.subject), attachments: attachments.length, entries },
  };
}

/**
 * The formatted body first: it is what a person sees, it keeps tables, and a plain
 * version that says something else cannot slip past unseen.
 */
function messageBody(body, ctx) {
  if (body.html) {
    const result = htmlToText(body.html);
    noteHidden(ctx, result);
    if (result.text) return result.text;
  }
  const plain = compactText(body.text ?? '');
  if (plain) {
    if (body.html) {
      ctx.note('The formatted version of this message shows no text. What is shown here is its plain version, which most mail programs do not display.');
    }
    return plain;
  }
  if (body.rtf && body.rtf.length) {
    try {
      const { text, hidden } = rtfToText(body.rtf, ctx);
      if (hidden) ctx.note('Some text in this message is marked hidden; it was left out.');
      return text;
    } catch {
      ctx.note('The formatted body of this message could not be read.');
    }
  }
  return '';
}
