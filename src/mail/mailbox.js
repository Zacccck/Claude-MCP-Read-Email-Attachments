import { UserError } from '../errors.js';
import { mailError } from './graph.js';

// What this extension can do in a mailbox, in plain operations.

const MB = 1024 * 1024;
const SINGLE_FILE_LIMIT = 3 * MB; // Graph takes smaller files in one request, larger ones in slices
const SINGLE_EMAIL_LIMIT = 2.5 * MB; // all files of an email that goes out in one request
const SLICE_BYTES = 12 * 320 * 1024; // must stay below 4 MB
const PAGE = 100;
const MAX_PAGES = 5;
const LIST_FIELDS = 'id,subject,from,receivedDateTime,hasAttachments,isRead,isDraft,flag,bodyPreview';

const FOLDERS = {
  inbox: 'inbox',
  sent: 'sentitems',
  'sent items': 'sentitems',
  sentitems: 'sentitems',
  drafts: 'drafts',
  archive: 'archive',
  deleted: 'deleteditems',
  'deleted items': 'deleteditems',
  deleteditems: 'deleteditems',
  trash: 'deleteditems',
  junk: 'junkemail',
  'junk email': 'junkemail',
  junkemail: 'junkemail',
  spam: 'junkemail',
  outbox: 'outbox',
};

/** IDs copied from a link in Outlook on the web are written a little differently. */
function cleanId(id) {
  let text = String(id ?? '').trim();
  try {
    text = decodeURIComponent(text);
  } catch {
    // a "%" that is not part of an encoding
  }
  text = text.replace(/\//g, '-').replace(/\+/g, '_');
  if (!/^[A-Za-z0-9_=-]{10,1024}$/.test(text)) throw mailError('bad_id');
  return encodeURIComponent(text);
}

/** Plain words only, so nothing a person types can turn into search operators. */
const searchWords = (value) =>
  (String(value ?? '').normalize('NFC').toLowerCase().match(/[\p{L}\p{N}][\p{L}\p{N}@._'-]*/gu) ?? []).slice(0, 12);

const person = (recipient) => ({
  name: String(recipient?.emailAddress?.name ?? ''),
  address: String(recipient?.emailAddress?.address ?? ''),
});

const recipients = (addresses) => addresses.map((address) => ({ emailAddress: { address } }));

const kindOf = (attachment) => String(attachment?.['@odata.type'] ?? '').split('.').pop() || 'fileAttachment';

/** `yyyy-mm-dd` on the calendar of this computer, as a moment. */
const startOfDay = (day, plusDays = 0) => {
  const [year, month, date] = day.split('-').map(Number);
  return new Date(year, month - 1, date + plusDays).getTime();
};

const query = (parameters) =>
  Object.entries(parameters)
    .filter(([, value]) => value !== undefined && value !== '')
    .map(([name, value]) => `${name}=${encodeURIComponent(value)}`)
    .join('&');

const escapeText = (text) => String(text).replace(/[&<>]/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[char]);

/** Plain text for a place where Outlook wants HTML: above the quoted email of a reply. */
export const textToHtml = (text) =>
  `<div style="font-family:Aptos,Calibri,Arial,sans-serif;font-size:12pt">${escapeText(text).replace(/\r\n?|\n/g, '<br>')}</div>`;

/** Puts our text above the quoted original. */
export function insertAtTop(documentHtml, addition) {
  const open = documentHtml.search(/<body[\s>]/i);
  const at = open < 0 ? 0 : documentHtml.indexOf('>', open) + 1;
  return `${documentHtml.slice(0, at)}${addition}<br>${documentHtml.slice(at)}`;
}

/**
 * @param {ReturnType<import('./graph.js').createGraph>} graph
 * @param {string} owner 'me', or the address of another mailbox the person may open
 */
export function createMailbox(graph, owner = 'me') {
  const root = owner === 'me' ? '/me' : `/users/${encodeURIComponent(owner)}`;
  const messagePath = (id) => `${root}/messages/${cleanId(id)}`;

  /** The path of a folder, from one of the usual names, an ID, or the name the person gave it. */
  async function folderPath(folder) {
    const name = String(folder ?? '').trim();
    const key = name.toLowerCase();
    if (!key || key === 'all' || key === 'messages') return `${root}/messages`;
    if (FOLDERS[key]) return `${root}/mailFolders/${FOLDERS[key]}/messages`;
    if (/^[A-Za-z0-9_=+/-]{40,}$/.test(name)) return `${root}/mailFolders/${cleanId(name)}/messages`;

    const fields = query({ $select: 'id,displayName,childFolderCount', $top: PAGE });
    const names = [];
    const queue = [`${root}/mailFolders?${fields}`];
    for (let round = 0; round < 12 && queue.length; round += 1) {
      const { value = [] } = (await graph.get(queue.shift())) ?? {};
      for (const item of value) {
        if (String(item.displayName).toLowerCase() === key) return `${root}/mailFolders/${cleanId(item.id)}/messages`;
        names.push(item.displayName);
        if (item.childFolderCount > 0) queue.push(`${root}/mailFolders/${cleanId(item.id)}/childFolders?${fields}`);
      }
    }
    throw new UserError('no_folder', `There is no folder with the name "${name}". Folders in this mailbox: ${names.slice(0, 40).join(', ')}.`);
  }

  async function attachments(messageId) {
    const { value = [] } = (await graph.get(`${messagePath(messageId)}/attachments?${query({ $select: 'id,name,contentType,size,isInline', $top: PAGE })}`)) ?? {};
    return value.map((item) => ({
      id: String(item.id),
      name: String(item.name ?? ''),
      contentType: String(item.contentType ?? ''),
      size: Number(item.size) || 0,
      // Some mail programs mark every file as inline. Only a picture can really sit inside the text.
      inline: Boolean(item.isInline) && /^image\//i.test(item.contentType ?? ''),
      kind: kindOf(item),
    }));
  }

  const postFile = (id, { name, contentType, bytes }) =>
    graph.post(`${messagePath(id)}/attachments`, fileEntry({ name, contentType, bytes }), { timeoutMs: 180_000 });

  const fileEntry = ({ name, contentType, bytes }) => ({
    '@odata.type': '#microsoft.graph.fileAttachment',
    name,
    contentType,
    contentBytes: bytes.toString('base64'),
  });

  async function uploadSlices(id, { name, contentType, bytes }) {
    const session = await graph.post(`${messagePath(id)}/attachments/createUploadSession`, {
      AttachmentItem: { attachmentType: 'file', name, size: bytes.length, contentType },
    });
    for (let start = 0; start < bytes.length; start += SLICE_BYTES) {
      await graph.putSlice(session.uploadUrl, bytes.subarray(start, start + SLICE_BYTES), start, bytes.length);
    }
  }

  async function attach(id, file) {
    const ways = file.bytes.length < SINGLE_FILE_LIMIT ? [postFile, uploadSlices] : [uploadSlices, postFile];
    try {
      await ways[0](id, file);
    } catch (error) {
      // Close to the limit it is Microsoft who decides which way is the right one.
      const close = Math.abs(file.bytes.length - SINGLE_FILE_LIMIT) < 0.3 * MB;
      if (!close || !['rejected', 'too_large'].includes(error.code)) throw error;
      await ways[1](id, file);
    }
  }

  return {
    attachments,

    /**
     * Emails, newest first. With words Microsoft searches the whole text; without words
     * the emails are looked through one by one. `keep` has the last word on each email.
     */
    async find({ folder, words, from, subject, fileName, withAttachments, unread, flagged, after, before, limit, keep = () => true }) {
      const terms = [
        ...searchWords(words),
        ...searchWords(from).map((word) => `from:${word}`),
        ...searchWords(subject).map((word) => `subject:${word}`),
        ...searchWords(fileName).map((word) => `attachment:${word}`),
      ];
      const start = after ? startOfDay(after) : -Infinity;
      const end = before ? startOfDay(before, 1) : Infinity;

      const parameters = { $select: LIST_FIELDS, $top: PAGE };
      if (terms.length) {
        // Graph does not combine $search with $filter or $orderby. The results come newest first.
        if (withAttachments) terms.push('hasAttachments:true');
        parameters.$search = `"${terms.join(' AND ')}"`;
      } else {
        const conditions = [
          withAttachments && 'hasAttachments eq true',
          unread && 'isRead eq false',
          flagged && "flag/flagStatus eq 'flagged'",
          Number.isFinite(end) && `receivedDateTime lt ${new Date(end).toISOString()}`,
        ].filter(Boolean);
        // Graph sorts a filtered list only when the date is the first thing in the filter.
        if (conditions.length || after) {
          conditions.unshift(`receivedDateTime ge ${new Date(Math.max(start, 0)).toISOString()}`);
          parameters.$filter = conditions.join(' and ');
        }
        parameters.$orderby = 'receivedDateTime desc';
      }

      const found = [];
      let looked = 0;
      let path = `${await folderPath(folder)}?${query(parameters)}`;
      for (let page = 0; page < MAX_PAGES && path && found.length < limit; page += 1) {
        const data = await graph.get(path);
        const items = data?.value ?? [];
        for (const item of items) {
          looked += 1;
          const time = Date.parse(item.receivedDateTime ?? '');
          if ((withAttachments && !item.hasAttachments) || (unread && item.isRead !== false)) continue;
          if ((flagged && item.flag?.flagStatus !== 'flagged') || time < start || time >= end) continue;
          const message = {
            id: String(item.id),
            subject: String(item.subject ?? ''),
            from: person(item.from),
            received: item.receivedDateTime,
            hasAttachments: Boolean(item.hasAttachments),
            isUnread: item.isRead === false,
            isDraft: Boolean(item.isDraft),
            isFlagged: item.flag?.flagStatus === 'flagged',
            preview: String(item.bodyPreview ?? ''),
          };
          if (!keep(message)) continue;
          found.push(message);
          if (found.length >= limit) break;
        }
        if (Date.parse(items.at(-1)?.receivedDateTime ?? '') < start) path = null;
        else path = graph.nextPath(data?.['@odata.nextLink']);
      }
      return { messages: found, looked, more: Boolean(path) || found.length >= limit };
    },

    async message(messageId) {
      const fields = 'id,subject,from,replyTo,toRecipients,ccRecipients,receivedDateTime,hasAttachments,isDraft,body,webLink';
      const item = await graph.get(`${messagePath(messageId)}?${query({ $select: fields })}`);
      return {
        id: String(item.id),
        subject: String(item.subject ?? ''),
        from: person(item.from),
        replyTo: (item.replyTo ?? []).map(person),
        to: (item.toRecipients ?? []).map(person),
        cc: (item.ccRecipients ?? []).map(person),
        received: item.receivedDateTime,
        isDraft: Boolean(item.isDraft),
        isHtml: String(item.body?.contentType ?? '').toLowerCase() === 'html',
        body: String(item.body?.content ?? ''),
        attachments: await attachments(messageId),
      };
    },

    /** The original file of an attachment. An email attached to an email arrives as an .eml file. */
    async download(messageId, attachmentId, maxBytes) {
      const path = `${messagePath(messageId)}/attachments/${cleanId(attachmentId)}`;
      const meta = await graph.get(`${path}?${query({ $select: 'id,name,contentType,size,isInline' })}`);
      const kind = kindOf(meta);
      if (kind === 'referenceAttachment') {
        throw new UserError('cloud_link', 'This attachment is only a link to a file in OneDrive or SharePoint. Open the file there; this extension cannot read it.');
      }
      if (Number(meta.size) > maxBytes * 1.4) throw mailError('too_large'); // the size counts the encoded form
      const bytes = await graph.download(`${path}/$value`, maxBytes);
      if (kind !== 'itemAttachment') return { bytes, name: String(meta.name || 'attachment'), contentType: String(meta.contentType ?? '') };

      const head = bytes.subarray(0, 64).toString('latin1');
      const [extension, contentType] = head.includes('BEGIN:VCALENDAR')
        ? ['ics', 'text/calendar']
        : head.includes('BEGIN:VCARD')
          ? ['vcf', 'text/vcard']
          : ['eml', 'message/rfc822'];
      return { bytes, name: `${meta.name || 'attached email'}.${extension}`, contentType };
    },

    /**
     * Saves an email as a draft or sends it.
     * @returns {Promise<{ sent: boolean, draftId?: string, webLink?: string, to: string[], cc: string[], bcc: string[], subject: string }>}
     */
    async compose({ to = [], cc = [], bcc = [], subject, body = '', isHtml = false, files = [], replyTo, replyAll = false, send = false, keepCopy = true }) {
      const fields = {
        ...(subject === undefined ? {} : { subject }),
        ...(to.length ? { toRecipients: recipients(to) } : {}),
        ...(cc.length ? { ccRecipients: recipients(cc) } : {}),
        ...(bcc.length ? { bccRecipients: recipients(bcc) } : {}),
      };
      const total = files.reduce((sum, file) => sum + file.bytes.length, 0);
      const inOneRequest = !replyTo && total <= SINGLE_EMAIL_LIMIT;
      const whole = () => ({
        subject: '',
        ...fields,
        body: { contentType: isHtml ? 'HTML' : 'Text', content: body },
        ...(files.length && inOneRequest ? { attachments: files.map(fileEntry) } : {}),
      });

      if (send && inOneRequest) {
        await graph.post(`${root}/sendMail`, { message: whole(), saveToSentItems: keepCopy }, { final: true, timeoutMs: 180_000 });
        return { sent: true, to, cc, bcc, subject: subject ?? '' };
      }
      if (send && !keepCopy) {
        throw new UserError('needs_copy', 'Outlook always keeps a copy in "Sent Items" for a reply and for files of more than 2.5 MB. Nothing was sent. Leave out save_to_sent, or send it without the large file.');
      }

      let draft;
      if (replyTo) {
        draft = await graph.post(`${messagePath(replyTo)}/${replyAll ? 'createReplyAll' : 'createReply'}`, {});
        const content = insertAtTop(String(draft.body?.content ?? ''), isHtml ? body : textToHtml(body));
        draft = { ...draft, ...(await graph.patch(messagePath(draft.id), { ...fields, body: { contentType: 'HTML', content } })) };
      } else {
        draft = await graph.post(`${root}/messages`, whole(), { timeoutMs: 180_000 });
      }
      try {
        if (!inOneRequest) for (const file of files) await attach(draft.id, file);
      } catch (error) {
        // An email without its files must not stay behind and be sent by mistake.
        const removed = await graph.remove(messagePath(draft.id)).then(() => true, () => false);
        throw new UserError(error.code ?? 'rejected', `${error.message} Nothing was sent.${removed ? '' : ' An unfinished draft is still in the Drafts folder.'}`);
      }
      const addresses = (list) => (list ?? []).map((item) => person(item).address).filter(Boolean);
      const result = {
        sent: false,
        draftId: String(draft.id),
        webLink: draft.webLink,
        to: addresses(draft.toRecipients),
        cc: addresses(draft.ccRecipients),
        bcc: addresses(draft.bccRecipients),
        subject: String(draft.subject ?? ''),
      };
      if (!send) return result;
      if (!result.to.length && !result.cc.length && !result.bcc.length) throw mailError('bad_recipient');
      try {
        await graph.post(`${messagePath(draft.id)}/send`, undefined, { final: true });
      } catch (error) {
        if (error.code === 'unsure') throw error;
        throw new UserError(error.code ?? 'rejected', `${error.message} It was not sent; the finished draft is in the Drafts folder.`);
      }
      return { ...result, sent: true };
    },
  };
}
