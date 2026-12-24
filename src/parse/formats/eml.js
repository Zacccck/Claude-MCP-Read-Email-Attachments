import PostalMime from 'postal-mime';
import { renderMessage, formatMailbox, formatDate } from '../mail-part.js';
import { ParseError } from '../errors.js';

// Email files (.eml, message/rfc822). Attached emails are kept whole as attachments,
// so each one is opened by its own nested parse, within the depth limit.

const EXTENSIONS = {
  'message/rfc822': '.eml',
  'text/plain': '.txt',
  'text/html': '.html',
  'text/calendar': '.ics',
  'text/csv': '.csv',
  'application/pdf': '.pdf',
  'image/png': '.png',
  'image/jpeg': '.jpg',
  'image/gif': '.gif',
  'application/vnd.ms-outlook': '.msg',
};

function addressList(list) {
  const out = [];
  for (const address of list ?? []) {
    if (address.group) out.push(...address.group.map((member) => formatMailbox(member.name, member.address)));
    else out.push(formatMailbox(address.name, address.address));
  }
  return out.filter(Boolean).join(', ');
}

export async function parse(input, ctx) {
  let email;
  try {
    email = await PostalMime.parse(input.bytes, {
      forceRfc822Attachments: true,
      attachmentEncoding: 'arraybuffer',
      maxNestingDepth: 64,
      maxPartCount: 2000,
      maxHeadersSize: 1024 * 1024,
    });
  } catch {
    throw new ParseError('corrupt', 'This email seems to be damaged and could not be opened.');
  }
  ctx.checkTime();

  const attachments = (email.attachments ?? []).map((attachment, index) => {
    const content = attachment.content;
    const bytes = Buffer.isBuffer(content)
      ? content
      : content instanceof ArrayBuffer
        ? Buffer.from(content)
        : Buffer.from(content.buffer ?? content, content.byteOffset ?? 0, content.byteLength ?? undefined);
    const mimeType = String(attachment.mimeType ?? '').toLowerCase();
    let name = attachment.filename || attachment.description || `attachment ${index + 1}${EXTENSIONS[mimeType] ?? ''}`;
    if (mimeType === 'message/rfc822' && !/\.(eml|msg)$/i.test(name)) name += '.eml';
    const inline = Boolean(attachment.related) || (attachment.disposition === 'inline' && mimeType.startsWith('image/'));
    return {
      name,
      size: bytes.length,
      contentType: mimeType,
      load: () => bytes,
      noPreview: inline && mimeType.startsWith('image/'),
      label: inline && mimeType.startsWith('image/') ? 'inline picture' : '',
    };
  });

  return renderMessage({
    input,
    ctx,
    kind: 'eml',
    header: {
      from: email.from ? addressList([email.from]) : '',
      to: addressList(email.to),
      cc: addressList(email.cc),
      bcc: addressList(email.bcc),
      date: formatDate(email.date),
      subject: email.subject ?? '',
    },
    body: { text: email.text, html: email.html },
    attachments,
  });
}
