// Builds .eml messages for tests.

function base64Lines(buffer) {
  return Buffer.from(buffer).toString('base64').replace(/.{1,76}/g, '$&\r\n');
}

/**
 * @param {object} message
 * @param {string} [message.text]
 * @param {string} [message.html]
 * @param {Array<{ name?: string, type: string, data: Buffer|string, inline?: boolean, cid?: string }>} [message.attachments]
 */
export function buildEml({
  from = 'Alice Example <alice@example.com>',
  to = 'Bob Example <bob@example.com>',
  cc,
  subject = 'Example Corp update',
  date = 'Mon, 02 Mar 2026 09:30:00 +0000',
  text,
  html,
  attachments = [],
  boundary = 'b' + Math.random().toString(36).slice(2),
} = {}) {
  const headers = [`From: ${from}`, `To: ${to}`, ...(cc ? [`Cc: ${cc}`] : []), `Subject: ${subject}`, `Date: ${date}`, 'MIME-Version: 1.0'];
  const bodyParts = [];
  if (text !== undefined) bodyParts.push(`Content-Type: text/plain; charset=utf-8\r\nContent-Transfer-Encoding: 8bit\r\n\r\n${text}`);
  if (html !== undefined) bodyParts.push(`Content-Type: text/html; charset=utf-8\r\nContent-Transfer-Encoding: 8bit\r\n\r\n${html}`);

  let body;
  if (bodyParts.length > 1) {
    const alt = boundary + 'alt';
    body = `Content-Type: multipart/alternative; boundary="${alt}"\r\n\r\n${bodyParts.map((part) => `--${alt}\r\n${part}\r\n`).join('')}--${alt}--`;
  } else {
    body = bodyParts[0] ?? 'Content-Type: text/plain\r\n\r\n';
  }
  if (!attachments.length) return Buffer.from(headers.join('\r\n') + '\r\n' + body + '\r\n', 'utf8');

  const parts = [body];
  for (const attachment of attachments) {
    const data = Buffer.isBuffer(attachment.data) ? attachment.data : Buffer.from(attachment.data);
    if (attachment.type === 'message/rfc822') {
      parts.push(
        `Content-Type: message/rfc822${attachment.name ? `; name="${attachment.name}"` : ''}\r\nContent-Disposition: attachment${attachment.name ? `; filename="${attachment.name}"` : ''}\r\n\r\n${data.toString('utf8')}`
      );
      continue;
    }
    const disposition = attachment.inline ? 'inline' : 'attachment';
    parts.push(
      `Content-Type: ${attachment.type}${attachment.name ? `; name="${attachment.name}"` : ''}\r\nContent-Transfer-Encoding: base64\r\nContent-Disposition: ${disposition}${attachment.name ? `; filename="${attachment.name}"` : ''}${attachment.cid ? `\r\nContent-ID: <${attachment.cid}>` : ''}\r\n\r\n${base64Lines(data)}`
    );
  }
  const mixed = `Content-Type: multipart/mixed; boundary="${boundary}"`;
  return Buffer.from(
    [...headers, mixed].join('\r\n') + '\r\n\r\n' + parts.map((part) => `--${boundary}\r\n${part}\r\n`).join('') + `--${boundary}--\r\n`,
    'utf8'
  );
}

/** An email holding an email holding an email... `depth` levels deep. */
export function buildNestedEml(depth) {
  let message = buildEml({ subject: 'Level 0', text: 'Innermost message.' });
  for (let level = 1; level < depth; level += 1) {
    message = buildEml({
      subject: `Level ${level}`,
      text: `Message at level ${level}.`,
      attachments: [{ name: `level-${level - 1}.eml`, type: 'message/rfc822', data: message }],
    });
  }
  return message;
}
