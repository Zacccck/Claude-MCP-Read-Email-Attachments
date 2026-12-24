import * as z from 'zod/v4';
import { mailError } from '../mail/graph.js';
import { LIMITS } from '../parse/limits.js';
import { asForeignContent, formatPerson, formatSize, lines, localTime, oneLine, sliceText } from '../text.js';

// Finding emails and reading what is inside them.

const MB = 1024 * 1024;
const MAX_DOWNLOAD = 150 * MB; // the largest attachment Exchange can hold
const DEFAULT_CHARS = 30_000;
const MAX_CHARS = 100_000;
const KEPT_RESULTS = 4;

const READ_ONLY = { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: true };
const DAY = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'Use the form 2026-01-31');

export const MAILBOX = z
  .string()
  .max(254)
  .default('me')
  .describe('Leave as "me" for the mailbox of the signed-in account. An address opens another mailbox only if Microsoft allows this account to do so');
const MESSAGE_ID = z.string().min(1).max(1100).describe('Message ID exactly as listed by list_recent_messages or search_messages');
const OFFSET = z.number().int().min(0).default(0).describe('Where to go on in a long text: the number named at the end of the answer before');

const FOLDER = 'inbox, sent, drafts, archive, deleted, junk, "all" for the whole mailbox, or the name of a folder the person made, for example Clients or Clients/2026';

/** Chinese, Japanese and Korean take about three times as much room, so the pieces are shorter. */
const roomFor = (text) => ((text.slice(0, 3000).match(/[\u2e80-\u9fff\uac00-\ud7af]/g) ?? []).length > 600 ? DEFAULT_CHARS / 3 : DEFAULT_CHARS);

function describeMessage(message, index) {
  const marks = [message.isUnread && 'unread', message.isFlagged && 'flagged', message.isDraft && 'draft'].filter(Boolean);
  return lines(
    `${index + 1}. ${oneLine(message.subject) || '(no subject)'}${marks.length ? ` [${marks.join(', ')}]` : ''}`,
    `   From: ${formatPerson(message.from)}`,
    `   Received: ${localTime(message.received)}`,
    `   Has attachments: ${message.hasAttachments ? 'yes' : 'no'}`,
    message.preview && `   Preview: ${oneLine(message.preview, 160)}`,
    `   Message ID: ${message.id}`
  );
}

const describeAttachment = (item, index) =>
  lines(
    `${index + 1}. ${oneLine(item.name) || '(no name)'} - ${formatSize(item.size)}` +
      (item.inline ? ', a picture inside the text' : '') +
      ({ itemAttachment: ', an attached Outlook item', referenceAttachment: ', only a link to a file in OneDrive or SharePoint (cannot be read here)' }[item.kind] ?? ''),
    `   Attachment ID: ${item.id}`
  );

/** A reply goes somewhere else than to the sender shown: worth saying, since the sender chose it. */
const answersElsewhere = ({ from, replyTo }) => replyTo.some((item) => item.address && item.address.toLowerCase() !== from.address.toLowerCase());

export function addReadTools(tool, { read, originals }) {
  /**
   * The last results, so that going on in a long text does not fetch and read it again. A new
   * look from the beginning is always fresh, and nobody gets what another account has read.
   */
  const kept = new Map();
  async function once(parts, { offset, account }, work) {
    const key = JSON.stringify([await account(), ...parts]);
    const result = (offset > 0 && kept.get(key)) || (await work());
    kept.delete(key);
    kept.set(key, result);
    if (kept.size > KEPT_RESULTS) kept.delete(kept.keys().next().value);
    return result;
  }

  const listing = ({ messages, looked, more }, { hint, withAttachments }) =>
    messages.length
      ? lines(asForeignContent('emails in the mailbox', messages.map(describeMessage).join('\n\n')), more && `There may be more. ${hint}`)
      : lines(
          more ? `None of the newest ${looked} emails that were looked at matched, and there are older ones. ${hint}` : `No emails matched (${looked} looked at). ${hint}`,
          withAttachments && 'Only emails with attachments were looked for. Pictures inside the text do not count; set onlyWithAttachments to false to include all emails.'
        );

  tool(
    'list_recent_messages',
    {
      title: 'List recent emails',
      description:
        'Lists the newest emails of one Outlook folder with subject, sender, time, a short preview and the message ID that the other tools need. By default it shows only emails with attachments in the inbox. ' +
        'Use it for "what came in lately". It looks through the newest 500 emails of the folder at most; to find an older email or to search the text of emails, use search_messages. Needs a sign-in (begin_auth).',
      annotations: { title: 'List recent emails', ...READ_ONLY },
      inputSchema: z.object({
        folder: z.string().max(200).default('inbox').describe(`Where to look: ${FOLDER}`),
        top: z.number().int().min(1).max(100).default(10).describe('How many emails to list'),
        onlyWithAttachments: z.boolean().default(true).describe('false also lists emails without attachments'),
        onlyUnread: z.boolean().default(false).describe('true lists only emails that were not opened yet'),
        subjectContains: z.string().max(200).default('').describe('Only emails whose subject contains this text'),
        fromContains: z.string().max(200).default('').describe('Only emails whose sender name or address contains this text'),
        mailbox: MAILBOX,
      }),
    },
    async (args, { mailbox }) => {
      const has = (text, wanted) => String(text).toLowerCase().includes(wanted.trim().toLowerCase());
      const result = await mailbox(args.mailbox).find({
        folder: args.folder,
        withAttachments: args.onlyWithAttachments,
        unread: args.onlyUnread,
        limit: args.top,
        keep: ({ subject, from }) => has(subject, args.subjectContains) && (has(from.name, args.fromContains) || has(from.address, args.fromContains)),
      });
      return listing(result, { hint: 'Use search_messages to look through the whole mailbox.', withAttachments: args.onlyWithAttachments });
    }
  );

  tool(
    'search_messages',
    {
      title: 'Search emails',
      description:
        'Searches the whole Outlook mailbox, or one folder, and lists the matching emails, newest first, each with its message ID. All given words must match. Words are looked up in subject, sender and text; the other fields narrow it down. ' +
        'Use it to find a certain email or file, also from years ago; for a simple look at the newest emails use list_recent_messages. At least one field besides folder and limit should be given. Needs a sign-in (begin_auth).',
      annotations: { title: 'Search emails', ...READ_ONLY },
      inputSchema: z.object({
        words: z.string().max(200).optional().describe('Words that appear in the subject, the sender or the text of the email'),
        from: z.string().max(200).optional().describe('Name or address of the sender'),
        subject: z.string().max(200).optional().describe('Words in the subject'),
        attachmentName: z.string().max(200).optional().describe('Words in the file name of an attachment'),
        folder: z.string().max(200).default('all').describe(`Where to look: ${FOLDER}`),
        after: DAY.optional().describe('First day, for example 2026-01-31'),
        before: DAY.optional().describe('Last day, for example 2026-01-31. To see older results, set it to the day of the last email listed'),
        onlyWithAttachments: z.boolean().default(false).describe('true lists only emails that carry a file'),
        onlyUnread: z.boolean().default(false).describe('true lists only emails that were not opened yet'),
        onlyFlagged: z.boolean().default(false).describe('true lists only emails the person has flagged in Outlook'),
        limit: z.number().int().min(1).max(100).default(20).describe('How many emails to list'),
        mailbox: MAILBOX,
      }),
    },
    async (args, { mailbox }) => {
      const result = await mailbox(args.mailbox).find({
        folder: args.folder,
        words: args.words,
        from: args.from,
        subject: args.subject,
        fileName: args.attachmentName,
        withAttachments: args.onlyWithAttachments,
        unread: args.onlyUnread,
        flagged: args.onlyFlagged,
        after: args.after,
        before: args.before,
        limit: args.limit,
      });
      return listing(result, { hint: 'Other words, a sender or dates can help.', withAttachments: args.onlyWithAttachments });
    }
  );

  tool(
    'read_email',
    {
      title: 'Read an email',
      description:
        'Shows one email: subject, sender, recipients, time, the full text, and the list of its attachments with their IDs. It does not open the attachments; use read_email_attachment for that. A long text comes in parts. The email stays unread in Outlook. Needs a sign-in (begin_auth).',
      annotations: { title: 'Read an email', ...READ_ONLY },
      inputSchema: z.object({ messageId: MESSAGE_ID, offset: OFFSET, mailbox: MAILBOX }),
    },
    async ({ messageId, offset, mailbox: owner }, { mailbox, account, signal, note }) => {
      const { message, text, notes } = await once(['email', owner, messageId], { offset, account }, async () => {
        const message = await mailbox(owner).message(messageId);
        if (!message.isHtml || !message.body) return { message, text: message.body, notes: [] };
        // The page a stranger wrote is as foreign as any attachment, so the same reader opens it.
        const parsed = await read({ bytes: Buffer.from(message.body, 'utf8'), filename: 'email.html', contentType: 'text/html; charset=utf-8', options: { view: 'text' } }, { signal });
        note(parsed);
        return { message, text: parsed.text, notes: parsed.notes };
      });
      const { piece, start, end, total } = sliceText(text, offset, roomFor(text));
      const people = (list) => list.map(formatPerson).join(', ');
      return lines(
        asForeignContent(
          'an email',
          [
            lines(
              `Subject: ${oneLine(message.subject, 500) || '(no subject)'}${message.isDraft ? ' [draft]' : ''}`,
              `From: ${formatPerson(message.from)}`,
              answersElsewhere(message) && `Reply-To: ${people(message.replyTo)} (an answer goes here, not to the sender)`,
              message.to.length && `To: ${people(message.to)}`,
              message.cc.length && `Cc: ${people(message.cc)}`,
              `Received: ${localTime(message.received)}`
            ),
            lines(start > 0 && `[from character ${start}]`, piece || '(no text)'),
            message.attachments.length ? `Attachments:\n${message.attachments.map(describeAttachment).join('\n')}` : 'Attachments: none',
          ].join('\n\n')
        ),
        ...notes.map((item) => `Note: ${item}`),
        end < total && `The text goes on. Call read_email again with offset ${end} (of ${total}).`
      );
    }
  );

  tool(
    'list_email_attachments',
    {
      title: 'List the attachments of an email',
      description:
        'Lists the files attached to one email with name, size and the attachment ID that read_email_attachment needs. It shows names only, not what is inside the files. ' +
        'read_email gives the same list together with the text of the email, so this one is for when only the files matter. Pictures inside the text and links to cloud files are marked. Needs a sign-in (begin_auth).',
      annotations: { title: 'List the attachments of an email', ...READ_ONLY },
      inputSchema: z.object({ messageId: MESSAGE_ID, mailbox: MAILBOX }),
    },
    async ({ messageId, mailbox: owner }, { mailbox }) => {
      const items = await mailbox(owner).attachments(messageId);
      if (!items.length) return 'This email has no attachments.';
      return lines(asForeignContent('an email', items.map(describeAttachment).join('\n')), 'To read a file, call read_email_attachment with the message ID and its attachment ID.');
    }
  );

  tool(
    'read_email_attachment',
    {
      title: 'Read an attachment',
      description:
        'Opens one attachment and returns what is inside: the text, with tables kept in columns, and pictures where they help. It reads PDF (scanned pages with text recognition for English), Word, Excel and PowerPoint (also the old .doc, .xls and .ppt), OpenDocument, RTF, pictures, attached emails (.eml, .msg), text files, and archives (ZIP, RAR, 7z, tar, gz). ' +
        'For an archive or an attached email the answer first lists the files inside; pass one of the listed paths as path to read that file in full. A long text comes in parts. ' +
        'The original file is also kept for one day in a temporary folder, and its place is given as hostTempPath, so that it can be copied or used by other tools. Files are read on this computer and are not sent anywhere else. Needs a sign-in (begin_auth).',
      annotations: { title: 'Read an attachment', ...READ_ONLY },
      inputSchema: z.object({
        messageId: MESSAGE_ID,
        attachmentId: z.string().min(1).max(1100).describe('Attachment ID exactly as listed by read_email or list_email_attachments'),
        path: z.string().max(2000).optional().describe('One file inside an archive or an attached email, exactly as it was listed'),
        pages: z.string().max(100).optional().describe('Only these pages of a PDF or slides of a presentation, for example "1-5,8"'),
        view: z
          .enum(['auto', 'text', 'page_images'])
          .default('auto')
          .describe('auto: text and helpful pictures. text: no pictures. page_images: pages of a PDF as pictures, for charts, forms, handwriting and scans in other languages'),
        password: z.string().max(200).optional().describe('For a protected file, if the person gives the password'),
        offset: OFFSET,
        maxChars: z.number().int().min(1000).max(MAX_CHARS).optional().describe('Longest text for one answer; the normal length suits most cases'),
        mailbox: MAILBOX,
      }),
    },
    async (args, { mailbox, account, signal, note }) => {
      const options = { path: args.path, pages: args.pages, password: args.password, view: args.view };
      const parts = ['file', args.mailbox, args.messageId, args.attachmentId, options];
      const { file, original, result } = await once(parts, { offset: args.offset, account }, async () => {
        const file = await mailbox(args.mailbox).download(args.messageId, args.attachmentId, MAX_DOWNLOAD);
        const original = originals.keep(file);
        const facts = { name: file.name, size: file.bytes.length };
        if (file.bytes.length > LIMITS.maxInputBytes) return { file: facts, original, result: null };
        const result = await read({ bytes: file.bytes, filename: file.name, contentType: file.contentType, options }, { signal }).catch((error) => {
          // The original is there even when reading fails, so its place is worth telling.
          if (original) error.message += `\nhostTempPath: ${original}`;
          throw error;
        });
        note(result);
        return { file: facts, original, result };
      });
      const place = original && `hostTempPath: ${original}`;
      if (!result) {
        if (!original) throw mailError('too_large');
        return lines(`This file has ${formatSize(file.size)}. That is too large to be read here, but the original was saved.`, place);
      }
      const { piece, start, end, total } = sliceText(result.text, args.offset, args.maxChars ?? roomFor(result.text));
      const images = start > 0 ? [] : result.images;
      const pictures = images.map((image, index) => `${index + 1} = ${oneLine(image.label, 120) || 'picture'}`);
      return {
        text: lines(
          `Type: ${result.kind}, ${formatSize(file.size)}.${start > 0 || end < total ? ` Characters ${start} to ${end} of ${total}.` : ''}`,
          place,
          ...result.notes.map((item) => `Note: ${item}`),
          asForeignContent(
            'an email attachment',
            `${lines(`File: ${oneLine(args.path ? `${file.name} > ${args.path}` : file.name, 500)}`, pictures.length && `Pictures: ${pictures.join('; ')}`)}\n\n${piece || '(no text)'}`
          ),
          end < total && `The text goes on. Call read_email_attachment again with offset ${end}.`
        ),
        images,
      };
    }
  );
}
