import * as z from 'zod/v4';
import { UserError } from '../errors.js';
import { loadOutgoingFiles } from '../files/outgoing.js';
import { formatSize, lines, oneLine } from '../text.js';
import { MAILBOX } from './read.js';

// Writing emails with files from this computer.

const ADDRESS = /^[^\s@<>,;"]+@[^\s@<>,;"]+\.[^\s@<>,;"]+$/;

/** `Smith, Ann <ann@x.com>`: one person, although there is a comma in the name. */
const ONE_PERSON = /^[^<>@]*<[^<>]+>$/;
const OUTSIDE_QUOTES = '(?=(?:[^"]*"[^"]*")*[^"]*$)';
const SEPARATORS = new RegExp(`[;\\n]+${OUTSIDE_QUOTES}`);
const COMMAS = new RegExp(`,+${OUTSIDE_QUOTES}`);

/** Accepts "a@x.com; Bob <b@y.com>" or a list, and returns plain addresses. */
export function toAddresses(value) {
  const items = (Array.isArray(value) ? value : [value ?? ''])
    .flatMap((item) => String(item).split(SEPARATORS))
    .flatMap((item) => (ONE_PERSON.test(item.trim()) ? item : item.split(COMMAS)))
    .map((item) => (/<([^<>]+)>\s*$/.exec(item)?.[1] ?? item).trim())
    .filter(Boolean);
  const wrong = items.find((item) => !ADDRESS.test(item));
  if (wrong) throw new UserError('bad_recipient', `"${oneLine(wrong, 100)}" is not an email address. Nothing was sent.`);
  return items.filter((item, index) => items.findIndex((other) => other.toLowerCase() === item.toLowerCase()) === index);
}

const PEOPLE = z.union([z.string().max(20_000), z.array(z.string().max(320)).max(500)]);

export function addSendTool(tool, { config }) {
  tool(
    'send_outlook_email',
    {
      title: 'Write or send an email with files',
      description:
        `Writes an email from the signed-in Outlook account, with files from this computer attached (up to ${formatSize(config.maxSendBytes)} together). By default it only saves a draft in Outlook, which the person checks and sends there. ` +
        'With send_now true the email goes out at once and cannot be taken back, so use that only when the person has agreed to the recipients, the text and the files. ' +
        'To answer an email, pass its ID as replyToMessageId; the quoted original is added below the text. The answer says "action":"sent" or "action":"draft_created". Needs a sign-in (begin_auth).',
      annotations: { title: 'Write or send an email with files', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true },
      inputSchema: z.object({
        to: PEOPLE.optional().describe('Recipients: one address, several separated by commas, or a list. For an answer it can be left out; then it goes to the sender of the original email'),
        cc: PEOPLE.optional().describe('Recipients of a copy, in the same form'),
        bcc: PEOPLE.optional().describe('Recipients of a hidden copy, in the same form'),
        subject: z.string().max(255).optional().describe('Subject line. For an answer it can be left out'),
        body: z.string().max(1_000_000).default('').describe('Text of the email'),
        bodyType: z.enum(['Text', 'HTML']).default('Text').describe('Text for plain text, HTML when the body is HTML'),
        attachments: z
          .array(z.string().max(4096))
          .max(50)
          .default([])
          .describe('Full paths of files on this computer, for example /Users/anna/Desktop/report.pdf or C:\\Users\\anna\\Desktop\\report.pdf. Files in hidden folders are refused'),
        send_now: z.boolean().default(false).describe('false saves a draft. true sends at once, without another check by the person'),
        save_to_sent: z.boolean().default(true).describe('Keep a copy in Sent Items when sending'),
        replyToMessageId: z.string().max(1100).optional().describe('Message ID of the email to answer'),
        replyAll: z.boolean().default(false).describe('With replyToMessageId: answer everybody who got the original email'),
        mailbox: MAILBOX,
      }),
    },
    async (args, { mailbox }) => {
      const [to, cc, bcc] = [args.to, args.cc, args.bcc].map(toAddresses);
      const replyTo = args.replyToMessageId?.trim();
      if (!replyTo && !to.length && (args.send_now || !(cc.length || bcc.length))) {
        throw new UserError('bad_recipient', 'At least one recipient is needed in "to". Nothing was sent.');
      }
      const files = await loadOutgoingFiles(args.attachments, config);
      const done = await mailbox(args.mailbox).compose({
        to,
        cc,
        bcc,
        subject: args.subject,
        body: args.body,
        isHtml: args.bodyType === 'HTML',
        files,
        replyTo,
        replyAll: args.replyAll,
        send: args.send_now,
        keepCopy: args.save_to_sent,
      });
      const facts = {
        action: done.sent ? 'sent' : 'draft_created',
        subject: done.subject,
        recipientCount: done.to.length + done.cc.length + done.bcc.length,
        attachmentCount: files.length,
        ...(done.sent ? { savedToSentItems: args.save_to_sent } : { draftId: done.draftId }),
      };
      return lines(
        done.sent ? 'The email was sent.' : 'Saved as a draft in Outlook. Nothing was sent.',
        `To: ${done.to.join(', ') || '(nobody yet)'}`,
        done.cc.length && `Cc: ${done.cc.join(', ')}`,
        done.bcc.length && `Bcc: ${done.bcc.join(', ')}`,
        `Subject: ${oneLine(done.subject, 255) || '(no subject)'}`,
        `Attachments: ${files.map((file) => `${file.name} (${formatSize(file.bytes.length)})`).join(', ') || 'none'}`,
        !done.sent && 'The person can check it in the Drafts folder and send it there.',
        !done.sent && done.webLink && `Open it in the browser: ${done.webLink}`,
        JSON.stringify(facts)
      );
    }
  );
}
