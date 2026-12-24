import { decodeText } from '../charset.js';
import { htmlToText, noteHidden } from '../html.js';
import { compactText } from '../text-util.js';
import { getExtension } from '../detect.js';

// Plain text and text-based formats (txt, csv, json, xml, ics, vcf, md, html).

function declaredCharset(contentType) {
  const match = /charset\s*=\s*"?([\w.:-]+)/i.exec(String(contentType ?? ''));
  return match ? match[1] : '';
}

function looksLikeMime(text) {
  const head = text.slice(0, 4000);
  return /^(mime-version|content-type|from|subject|date|message-id)\s*:/im.test(head) && /content-type\s*:\s*multipart\//i.test(head);
}

export async function parse(input, ctx) {
  const ext = getExtension(input.filename);
  const { text: decoded, encoding } = decodeText(input.bytes, declaredCharset(input.contentType));
  const meta = { encoding };

  if (input.type === 'html') {
    // A saved web archive (.mht) is a MIME message around the page.
    if (['mht', 'mhtml'].includes(ext) && looksLikeMime(decoded)) {
      const { parse: parseEmail } = await import('./eml.js');
      const part = await parseEmail(input, ctx);
      return { ...part, kind: 'html' };
    }
    const result = htmlToText(decoded);
    noteHidden(ctx, result);
    return { kind: 'html', text: result.text || '(This page has no readable text.)', meta };
  }

  let text = decoded;
  if (ext === 'json' && text.length < 5_000_000) {
    try {
      // Pretty-printing makes minified JSON readable; very deep input simply stays as it is.
      text = JSON.stringify(JSON.parse(text), null, 2);
    } catch {
      // not valid JSON, show as is
    }
  } else if (ext === 'ics' || ext === 'vcf') {
    text = text.replace(/\r?\n[ \t]/g, ''); // unfold continued lines
  }
  return { kind: 'text', text: compactText(text) || '(This file has no text.)', meta };
}
