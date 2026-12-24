import { createHash, randomBytes } from 'node:crypto';

// A stand-in for Microsoft's sign-in service and for Graph, as one fetch function. It is
// strict on purpose: what the real service refuses, it refuses too. All people, emails and
// files in the tests are invented.

const LOGIN = 'https://login.microsoftonline.com';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const UPLOAD = 'https://outlook.office.com/upload-session/';
const THREE_MB = 3 * 1024 * 1024;

const random = (bytes = 18) => randomBytes(bytes).toString('base64url');
const encode = (value) => Buffer.from(JSON.stringify(value)).toString('base64url');
const json = (body, status = 200, headers = {}) =>
  new Response(body === null ? null : JSON.stringify(body), { status, headers: { 'content-type': 'application/json', ...headers } });
/** Real error texts can hold private details, so these do too. No test may ever see them in an answer. */
const graphError = (status, code) => json({ error: { code, message: 'SECRET-DETAIL about someone@example.com' } }, status);
const loginError = (error, number) => json({ error, error_description: `AADSTS${number}: SECRET-DETAIL someone@example.com`, error_codes: [number] }, 400);

export const CLIENT_ID = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';
export const TENANT = '11111111-2222-4333-8444-555555555555';
/** The one that all personal accounts belong to */
const PERSONAL = '9188040d-6c67-4c5b-b112-36a304b66dad';
export const PEOPLE = {
  alice: { oid: '00000000-aaaa-4aaa-8aaa-000000000001', name: 'Alice Example', address: 'alice@example.com' },
  bob: { oid: '00000000-bbbb-4bbb-8bbb-000000000002', name: 'Bob Example', address: 'bob@example.com' },
  carla: { oid: '00000000-cccc-4ccc-8ccc-000000000003', name: 'Carla Example', address: 'carla@example.com', tenant: PERSONAL },
};
const tenantOf = (user) => PEOPLE[user].tenant ?? TENANT;
export const homeAccountId = (user) => `${PEOPLE[user].oid}.${tenantOf(user)}`;

/**
 * What the browser of a person does with the sign-in page. The code carries everything the
 * fake needs to know, so the page can be "opened" in another process than the fake.
 */
export async function signInWithBrowser(link, { user = 'alice', deny } = {}) {
  const query = new URL(link).searchParams;
  const back = query.get('redirect_uri');
  if (!/^http:\/\/localhost(:\d+)?\/?$/.test(back ?? '')) throw new Error(`unexpected way back: ${back}`);
  const form = new URLSearchParams({ state: query.get('state') });
  if (deny) {
    form.set('error', deny.error);
    form.set('error_description', deny.description ?? '');
  } else {
    form.set('code', encode({ user, challenge: query.get('code_challenge'), scope: query.get('scope'), back }));
    form.set('client_info', encode({ uid: PEOPLE[user].oid, utid: tenantOf(user) }));
  }
  return query.get('response_mode') === 'form_post' ? fetch(back, { method: 'POST', body: form }) : fetch(`${back}?${form}`);
}

export function createFakeMicrosoft({ now = Date.now } = {}) {
  const accessTokens = new Map();
  const refreshTokens = new Map();
  const deviceCodes = new Map();
  const uploads = new Map();
  const boxes = { alice: new Map(), bob: new Map(), carla: new Map() };
  const folders = [
    { id: 'inbox', displayName: 'Inbox' },
    { id: 'sentitems', displayName: 'Sent Items' },
    { id: 'drafts', displayName: 'Drafts' },
    { id: 'deleteditems', displayName: 'Deleted Items' },
    { id: 'archive', displayName: 'Archive' },
    { id: 'junkemail', displayName: 'Junk Email' },
  ];
  const sent = [];
  const requests = [];
  const state = {
    accessLifetime: 3600,
    /** Whether the person has typed the code: 'pending', 'declined', 'expired' or the name of a user. */
    codeEnteredBy: 'alice',
    /** Mailboxes other than their own that people may open. */
    delegated: {},
    /** Accept tokens from before this fake was started, for tests that start the program twice. */
    knowsOldTokens: false,
    /** Answers for the next requests that match, for tests of errors: [{ match, reply }] */
    replies: [],
  };

  // ---- the mailbox ----

  function addFolder(displayName, parent) {
    const id = `AAMkFOLDER${random(40)}=`;
    folders.push({ id, displayName, parent });
    return id;
  }

  function addMessage(user, { subject, body = 'Hello', bodyType = 'text', from = PEOPLE.bob, received = '2026-12-01T10:00:00Z', attachments = [], isDraft = false, isRead = true, flagged = false, to = [PEOPLE[user]], cc = [], bcc = [], replyTo = [], folder = 'inbox' }) {
    const id = `AAMkAG${random(60)}=`;
    const person = ({ name, address }) => ({ emailAddress: { name, address } });
    boxes[user].set(id, {
      id,
      immutableId: `AAkALg${random(60)}=`,
      folder,
      subject,
      isDraft,
      isRead,
      flag: { flagStatus: flagged ? 'flagged' : 'notFlagged' },
      body: { contentType: bodyType, content: body },
      from: person(from),
      toRecipients: to.map(person),
      ccRecipients: cc.map(person),
      bccRecipients: bcc.map(person),
      replyTo: replyTo.map(person),
      receivedDateTime: received,
      webLink: `https://outlook.office365.com/owa/?ItemID=${id.slice(0, 12)}`,
      attachments: attachments.map((item) => ({
        '@odata.type': `#microsoft.graph.${item.kind ?? 'fileAttachment'}`,
        id: `AAMkATT${random(60)}=`,
        name: item.name,
        contentType: item.contentType ?? 'application/octet-stream',
        bytes: Buffer.from(item.bytes ?? ''),
        isInline: item.inline ?? false,
      })),
    });
    return { id, attachmentIds: boxes[user].get(id).attachments.map((item) => item.id) };
  }

  const shown = ({ attachments, folder, immutableId, ...message }) => ({
    ...message,
    bodyPreview: message.body.content.replace(/<[^>]+>/g, ' ').slice(0, 255),
    hasAttachments: attachments.some((item) => !item.isInline),
  });
  const shownAttachment = ({ bytes, ...item }) => ({ ...item, size: Math.ceil(bytes.length * 1.37) });

  // ---- signing in ----

  const FULL_SCOPE = 'User.Read Mail.ReadWrite Mail.Send';
  function lookUp(tokens, token) {
    const user = /^\w+\.FAKE\w+\.(\w+)\./.exec(token ?? '')?.[1];
    return tokens.get(token) ?? (state.knowsOldTokens && user ? { user, scope: FULL_SCOPE, expiresAt: Infinity } : undefined);
  }

  function issue(user, scope) {
    const { oid, name, address } = PEOPLE[user];
    const tenant = tenantOf(user);
    const seconds = Math.floor(now() / 1000);
    const accessToken = `eyJ.FAKEACCESS.${user}.${random()}`;
    const refreshToken = `0.FAKEREFRESH.${user}.${random()}`;
    accessTokens.set(accessToken, { user, scope, expiresAt: now() + state.accessLifetime * 1000 });
    refreshTokens.set(refreshToken, { user, scope });
    const claims = { iss: `${LOGIN}/${tenant}/v2.0`, aud: CLIENT_ID, iat: seconds, nbf: seconds, exp: seconds + 3600, tid: tenant, oid, sub: `sub-${oid}`, name, preferred_username: address };
    return json({
      token_type: 'Bearer',
      scope,
      expires_in: state.accessLifetime,
      ext_expires_in: state.accessLifetime,
      access_token: accessToken,
      refresh_token: refreshToken,
      id_token: `${encode({ alg: 'RS256', typ: 'JWT' })}.${encode(claims)}.${random(32)}`,
      client_info: encode({ uid: oid, utid: tenant }),
    });
  }

  function deviceCode(form) {
    if (form.get('client_id') !== CLIENT_ID) return loginError('unauthorized_client', 700016);
    const code = random();
    deviceCodes.set(code, { scope: form.get('scope') });
    return json({ device_code: code, user_code: 'TEST-CODE', verification_uri: 'https://microsoft.com/devicelogin', expires_in: 900, interval: 1, message: 'SECRET-DETAIL' });
  }

  function token(form) {
    if (form.get('client_id') !== CLIENT_ID) return loginError('unauthorized_client', 700016);
    const grant = form.get('grant_type');
    if (/device_code$/.test(grant)) {
      const flow = deviceCodes.get(form.get('device_code'));
      if (!flow || state.codeEnteredBy === 'expired') return loginError('expired_token', 70020);
      if (state.codeEnteredBy === 'pending') return loginError('authorization_pending', 70016);
      if (state.codeEnteredBy === 'declined') return loginError('authorization_declined', 70018);
      return issue(state.codeEnteredBy, flow.scope);
    }
    if (grant === 'authorization_code') {
      const { user, challenge, scope, back } = JSON.parse(Buffer.from(form.get('code'), 'base64url'));
      const proof = createHash('sha256').update(form.get('code_verifier') ?? '').digest('base64url');
      if (proof !== challenge || back !== form.get('redirect_uri')) return loginError('invalid_grant', 501481);
      return issue(user, scope);
    }
    const saved = lookUp(refreshTokens, form.get('refresh_token'));
    return saved ? issue(saved.user, saved.scope) : loginError('invalid_grant', 700082);
  }

  // ---- Graph ----

  function listMessages(box, url, folder) {
    if (url.search.includes('+')) return graphError(400, 'BadRequest');
    const query = url.searchParams;
    const search = query.get('$search');
    const filter = query.get('$filter');
    const sorted = query.get('$orderby');
    if (search && (filter || sorted)) return graphError(400, 'SearchWithFilter');
    // The real service refuses such a filter when the sorted property is not the first condition.
    if (filter && sorted && !filter.startsWith('receivedDateTime ')) return graphError(400, 'InefficientFilter');
    let items = [...box.values()].filter((message) => !folder || message.folder === folder);

    if (search) {
      const inner = /^"(.+)"$/.exec(search)?.[1];
      if (!inner || /["()]/.test(inner)) return graphError(400, 'BadSearch');
      for (const term of inner.split(' AND ')) {
        const [, side, day] = /^received(>=|<=)(\d{4}-\d\d-\d\d)$/.exec(term) ?? [];
        if (day) {
          // Whole days, counted in UTC
          items = items.filter(({ receivedDateTime }) => (side === '>=' ? receivedDateTime.slice(0, 10) >= day : receivedDateTime.slice(0, 10) <= day));
          continue;
        }
        const [, property = '', word] = /^(?:(from|subject|attachment|hasAttachments):)?([^\s:]+)$/.exec(term) ?? [];
        if (!word) return graphError(400, 'BadSearch');
        items = items.filter((message) => {
          const from = `${message.from.emailAddress.name} ${message.from.emailAddress.address}`;
          const texts = {
            from,
            subject: message.subject,
            attachment: message.attachments.map((item) => item.name).join(' '),
            hasAttachments: String(shown(message).hasAttachments),
            '': `${from} ${message.subject} ${message.body.content}`,
          };
          return texts[property].toLowerCase().includes(word.toLowerCase());
        });
      }
    }
    for (const condition of filter?.split(' and ') ?? []) {
      const [, field, operator, value] = /^(\S+) (ge|lt|eq) (\S+)$/.exec(condition) ?? [];
      const day = (message) => Date.parse(message.receivedDateTime);
      const test = {
        'receivedDateTime ge': (message) => day(message) >= Date.parse(value),
        'receivedDateTime lt': (message) => day(message) < Date.parse(value),
        'hasAttachments eq': (message) => String(shown(message).hasAttachments) === value,
        'isRead eq': (message) => String(message.isRead) === value,
        'flag/flagStatus eq': (message) => `'${message.flag.flagStatus}'` === value,
      }[`${field} ${operator}`];
      if (!test) return graphError(400, 'BadFilter');
      items = items.filter(test);
    }
    items.sort((a, b) => b.receivedDateTime.localeCompare(a.receivedDateTime));
    if (search) items = items.slice(0, 1000); // more is never found
    return onePage(url, items.map(shown));
  }

  /** The part of a list that was asked for, with the link to the next one. */
  function onePage(url, items) {
    const top = Number(url.searchParams.get('$top') ?? 10);
    const skip = Number(url.searchParams.get('$skip') ?? 0);
    const rest = [...url.searchParams].filter(([name]) => name !== '$skip').map(([name, value]) => `${name}=${encodeURIComponent(value)}`);
    const next = `${url.origin}${url.pathname}?${rest.join('&')}&$skip=${skip + top}`;
    return json({ value: items.slice(skip, skip + top), ...(skip + top < items.length ? { '@odata.nextLink': next } : {}) });
  }

  const listFolders = (url, parent) =>
    onePage(
      url,
      folders
        .filter((folder) => folder.parent === parent)
        .map(({ id, displayName }) => ({ id, displayName, childFolderCount: folders.filter((folder) => folder.parent === id).length }))
    );

  function newMessage(user, body, extra = {}) {
    const people = (list) => (list ?? []).map(({ emailAddress }) => ({ name: emailAddress.name ?? '', address: emailAddress.address }));
    const { id } = addMessage(user, {
      subject: body.subject ?? '',
      body: body.body?.content ?? '',
      bodyType: String(body.body?.contentType ?? 'text').toLowerCase(),
      from: PEOPLE[user],
      to: people(body.toRecipients),
      cc: people(body.ccRecipients),
      bcc: people(body.bccRecipients),
      isDraft: true,
      folder: 'drafts',
      attachments: (body.attachments ?? []).map((item) => ({ name: item.name, contentType: item.contentType, bytes: Buffer.from(item.contentBytes, 'base64') })),
      ...extra,
    });
    return boxes[user].get(id);
  }

  async function graph(request, url) {
    const session = lookUp(accessTokens, /^Bearer (.+)$/.exec(request.headers.get('authorization') ?? '')?.[1]);
    if (!session || session.expiresAt < now()) return graphError(401, 'InvalidAuthenticationToken');
    const path = url.pathname.slice(new URL(GRAPH).pathname.length).split('/').slice(1).map(decodeURIComponent);
    const write = request.method !== 'GET';
    if (write && !session.scope.includes('Mail.ReadWrite')) return graphError(403, 'ErrorAccessDenied');
    const text = write ? await request.text() : '';
    if (text.length > 4 * 1024 * 1024) return graphError(413, 'RequestEntityTooLarge');
    const body = text ? JSON.parse(text) : null;

    let owner = session.user;
    if (path[0] === 'users') {
      const other = Object.keys(PEOPLE).find((user) => PEOPLE[user].address === path[1]);
      if (other !== session.user && !state.delegated[session.user]?.includes(other)) return graphError(403, 'ErrorAccessDenied');
      owner = other;
      path.splice(0, 2, 'me');
    }
    const box = boxes[owner];

    if (path[1] === 'mailFolders') {
      if (!path[2]) return listFolders(url, undefined);
      if (!folders.some((folder) => folder.id === path[2])) return graphError(404, 'ErrorItemNotFound');
      if (path[3] === 'childFolders') return listFolders(url, path[2]);
      return listMessages(box, url, path[2]);
    }
    if (path[1] === 'sendMail') {
      if (!session.scope.includes('Mail.Send')) return graphError(403, 'ErrorAccessDenied');
      const message = newMessage(owner, body.message);
      box.delete(message.id);
      sent.push({ user: owner, savedCopy: body.saveToSentItems !== false, ...message });
      return new Response(null, { status: 202 });
    }
    if (path[1] !== 'messages') return graphError(404, 'NotFound');
    if (!path[2]) return write ? json(shown(newMessage(owner, body)), 201) : listMessages(box, url);

    // The other kind of ID is known only when the request asks for it.
    const byOtherId = request.headers.get('prefer')?.includes('ImmutableId') && [...box.values()].find((message) => message.immutableId === path[2]);
    const message = byOtherId || box.get(path[2]);
    if (!message) return graphError(404, 'ErrorItemNotFound');

    if (!path[3]) {
      if (request.method === 'DELETE') {
        box.delete(message.id);
        return new Response(null, { status: 204 });
      }
      if (request.method === 'PATCH') {
        if (!message.isDraft) return graphError(400, 'ErrorInvalidRequest');
        Object.assign(message, body);
      }
      return json(shown(message));
    }
    if (path[3] === 'attachments' && path[4] === 'createUploadSession') {
      const id = random();
      if (body.AttachmentItem.size < THREE_MB) return graphError(400, 'ErrorAttachmentSizeShouldNotBeLessThanMinimumSize');
      uploads.set(id, { message, item: body.AttachmentItem, chunks: [], received: 0 });
      return json({ uploadUrl: UPLOAD + id }, 201);
    }
    if (path[3] === 'attachments' && write) {
      const bytes = Buffer.from(body.contentBytes, 'base64');
      if (bytes.length >= THREE_MB) return graphError(413, 'RequestEntityTooLarge');
      message.attachments.push({ '@odata.type': body['@odata.type'], id: `AAMkATT${random(60)}=`, name: body.name, contentType: body.contentType, bytes, isInline: false });
      return json({}, 201);
    }
    if (path[3] === 'attachments') {
      if (!url.searchParams.has('$select') && path[5] !== '$value') return graphError(500, 'TheTestWantsSelect'); // without it the files come along
      if (!path[4]) return json({ value: message.attachments.map(shownAttachment) });
      const attachment = message.attachments.find((item) => item.id === path[4]);
      if (!attachment) return graphError(404, 'ErrorItemNotFound');
      if (path[5] !== '$value') return json(shownAttachment(attachment));
      if (attachment['@odata.type'].endsWith('referenceAttachment')) return graphError(405, 'MethodNotAllowed');
      return new Response(attachment.bytes, { headers: { 'content-type': attachment.contentType } });
    }
    if (path[3] === 'send') {
      if (!session.scope.includes('Mail.Send')) return graphError(403, 'ErrorAccessDenied');
      if (!message.isDraft) return graphError(400, 'ErrorInvalidRequest');
      box.delete(message.id);
      sent.push({ user: owner, savedCopy: true, ...message });
      return new Response(null, { status: 202 });
    }
    if (['createReply', 'createReplyAll'].includes(path[3])) {
      const answerTo = message.replyTo.length ? message.replyTo : [message.from];
      const others = [...message.toRecipients, ...message.ccRecipients].filter((item) => item.emailAddress.address !== PEOPLE[owner].address);
      const draft = newMessage(owner, {
        subject: `RE: ${message.subject}`,
        body: { contentType: 'html', content: `<html><head></head><body class="x"><div>On that day someone wrote:</div>${message.body.content}</body></html>` },
        toRecipients: answerTo,
        ccRecipients: path[3] === 'createReplyAll' ? others : [],
      });
      return json(shown(draft), 201);
    }
    return graphError(404, 'NotFound');
  }

  async function uploadSlice(request, url) {
    const upload = uploads.get(url.pathname.split('/').pop());
    if (!upload || request.headers.has('authorization')) return graphError(400, 'BadUpload');
    const bytes = Buffer.from(await request.arrayBuffer());
    const [, start, end, total] = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(request.headers.get('content-range')).map(Number);
    const wrongSize = bytes.length >= 4 * 1024 * 1024 || (end + 1 < total && bytes.length % (320 * 1024) !== 0);
    if (start !== upload.received || end - start + 1 !== bytes.length || wrongSize) return graphError(400, 'BadSlice');
    upload.chunks.push(bytes);
    upload.received += bytes.length;
    if (upload.received < total) return json({ nextExpectedRanges: [`${upload.received}-`] });
    upload.message.attachments.push({ '@odata.type': '#microsoft.graph.fileAttachment', id: `AAMkATT${random(60)}=`, name: upload.item.name, contentType: upload.item.contentType, bytes: Buffer.concat(upload.chunks), isInline: false });
    return json({}, 201);
  }

  async function handle(input, init) {
    init?.signal?.throwIfAborted(); // the real fetch does not even start then
    const request = new Request(input, { ...init, ...(init?.body ? { duplex: 'half' } : {}) });
    const url = new URL(request.url);
    requests.push({ method: request.method, url: url.href, authorization: request.headers.get('authorization') });
    const special = state.replies.findIndex(({ match }) => match(request, url));
    if (special >= 0) return state.replies.splice(special, 1)[0].reply(request, init?.signal);
    if (url.origin === LOGIN) {
      const form = new URLSearchParams(await request.text());
      if (url.pathname.endsWith('/oauth2/v2.0/devicecode')) return deviceCode(form);
      if (url.pathname.endsWith('/oauth2/v2.0/token')) return token(form);
    }
    if (url.href.startsWith(UPLOAD)) return uploadSlice(request, url);
    if (url.href.startsWith(`${GRAPH}/`)) return graph(request, url);
    throw new TypeError('fetch failed');
  }

  return {
    fetch: handle,
    issue: async (user, scope = FULL_SCOPE) => (await issue(user, scope).json()).access_token,
    graphError,
    addMessage,
    addFolder,
    boxes,
    sent,
    requests,
    state,
    expireAccessTokens: () => accessTokens.clear(),
    revokeEverything() {
      accessTokens.clear();
      refreshTokens.clear();
    },
    revoke(user) {
      for (const tokens of [accessTokens, refreshTokens]) {
        for (const [token, saved] of tokens) if (saved.user === user) tokens.delete(token);
      }
    },
  };
}
