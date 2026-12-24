import msgreaderModule from '@kenjiuno/msgreader';
import { renderMessage, formatMailbox, formatDate } from '../mail-part.js';
import { decompressRtf } from './rtf.js';
import { decoderFor, codePageLabel } from '../charset.js';
import { ParseError } from '../errors.js';

// Outlook messages (.msg). Same output as .eml. An email attached inside is written
// out as a .msg of its own, so it opens through the same path as any other file.

const MsgReader = msgreaderModule.default ?? msgreaderModule;

function bodyHtml(fields) {
  if (fields.bodyHtml) return fields.bodyHtml;
  if (!fields.html?.length) return '';
  const label = codePageLabel(Number(fields.internetCodepage)) || 'utf-8';
  return (decoderFor(label) ?? new TextDecoder('utf-8')).decode(fields.html);
}

export async function parse(input, ctx) {
  let reader;
  let fields;
  try {
    const copy = input.bytes.buffer.slice(input.bytes.byteOffset, input.bytes.byteOffset + input.bytes.length);
    reader = new MsgReader(copy);
    fields = reader.getFileData();
  } catch {
    throw new ParseError('corrupt', 'This email seems to be damaged and could not be opened.');
  }
  if (!fields || fields.error) throw new ParseError('corrupt', 'This email seems to be damaged and could not be opened.');
  ctx.checkTime();

  const recipients = { to: [], cc: [], bcc: [] };
  for (const recipient of fields.recipients ?? []) {
    const address = recipient.smtpAddress || (String(recipient.email ?? '').includes('@') ? recipient.email : '');
    const list = recipients[recipient.recipType] ?? recipients.to;
    list.push(formatMailbox(recipient.name, address));
  }
  const senderAddress =
    fields.senderSmtpAddress || (String(fields.senderEmail ?? '').includes('@') ? fields.senderEmail : '') || fields.creatorSMTPAddress;

  let rtf = null;
  if (!fields.body && !fields.bodyHtml && !fields.html && fields.compressedRtf?.length) {
    try {
      rtf = decompressRtf(Buffer.from(fields.compressedRtf), ctx);
    } catch (error) {
      if (error instanceof ParseError && error.code === 'timeout') throw error;
      ctx.note('The formatted body of this message could not be read.');
    }
  }

  const attachments = (fields.attachments ?? []).map((attachment, index) => {
    const embedded = attachment.innerMsgContent === true;
    let name = attachment.fileName || attachment.fileNameShort || attachment.name || `attachment ${index + 1}`;
    if (embedded && !/\.msg$/i.test(name)) name += '.msg';
    const mimeType = String(attachment.attachMimeTag ?? '').toLowerCase();
    const inline = Boolean(attachment.attachmentHidden) || (Boolean(attachment.pidContentId) && mimeType.startsWith('image/'));
    return {
      name,
      size: Number.isFinite(attachment.contentLength) ? attachment.contentLength : undefined,
      contentType: embedded ? 'application/vnd.ms-outlook' : mimeType,
      load: () => {
        let content;
        try {
          content = reader.getAttachment(attachment)?.content;
        } catch {
          content = null;
        }
        if (!content) throw new ParseError('corrupt', 'This attached file could not be read.');
        return Buffer.from(content.buffer, content.byteOffset, content.byteLength);
      },
      noPreview: inline && /^image\//.test(mimeType),
      label: inline && /^image\//.test(mimeType) ? 'inline picture' : '',
    };
  });

  return renderMessage({
    input,
    ctx,
    kind: 'msg',
    header: {
      from: formatMailbox(fields.senderName, senderAddress),
      to: recipients.to.filter(Boolean).join(', '),
      cc: recipients.cc.filter(Boolean).join(', '),
      bcc: recipients.bcc.filter(Boolean).join(', '),
      date: formatDate(fields.messageDeliveryTime || fields.clientSubmitTime || fields.creationTime),
      subject: fields.subject ?? '',
    },
    body: { text: fields.body, html: bodyHtml(fields), rtf },
    attachments,
  });
}
