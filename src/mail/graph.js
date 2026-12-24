import { UserError } from '../errors.js';

// Speaks to Microsoft Graph, the official door to a mailbox. Every message shown to the
// person is written here: Microsoft's own error texts can hold addresses and IDs.

const BASE = 'https://graph.microsoft.com/v1.0';
const JSON_LIMIT = 16 * 1024 * 1024;
/** Other programs hand out IDs of this second kind. They are understood only with this header. */
const OTHER_IDS = 'IdType="ImmutableId"';
// Large files go to a host of Exchange, not of Graph.
const UPLOAD_HOST = /(^|\.)(office\.com|office365\.com|outlook\.com|microsoft\.com)$/;

const MESSAGES = {
  signed_out: 'Microsoft asks for a new sign-in. Call begin_auth.',
  forbidden: 'Microsoft does not allow this for the signed-in account. This extension has permission for the own mailbox of the person only.',
  not_found: 'This email or attachment was not found. It may have been moved or deleted, so look it up again.',
  bad_id: 'This is not a valid ID. Use the ID exactly as it was listed.',
  no_mailbox: 'This account has no mailbox at Microsoft 365 or Outlook.com, or the mailbox is on a server of the company. This extension cannot reach it.',
  busy: 'Microsoft is limiting requests right now. Try again in a minute.',
  unavailable: 'Microsoft 365 did not answer. Try again in a moment.',
  rejected: 'Microsoft did not accept this request.',
  too_large: 'This is larger than Microsoft or this extension accepts.',
  bad_recipient: 'Microsoft did not accept one of the addresses. Check them for typing errors.',
  send_blocked: 'Microsoft blocks sending from this account at the moment. Signing in at https://outlook.office.com or https://outlook.com usually shows the reason.',
  mailbox_full: 'The mailbox is full, so Microsoft did not accept this.',
  unsure: 'Microsoft did not confirm whether the email was sent. Look into "Sent Items" before sending it again.',
  aborted: 'The request was cancelled.',
};
export const mailError = (code) => new UserError(code, MESSAGES[code]);

const BY_NAME = {
  ErrorItemNotFound: 'not_found',
  ResourceNotFound: 'not_found',
  ErrorInvalidIdMalformed: 'bad_id',
  ErrorInvalidId: 'bad_id',
  MailboxNotEnabledForRESTAPI: 'no_mailbox',
  MailboxNotSupportedForRESTAPI: 'no_mailbox',
  ErrorAccessDenied: 'forbidden',
  ErrorSendAsDenied: 'forbidden',
  ErrorInvalidRecipients: 'bad_recipient',
  ErrorMessageSizeExceeded: 'too_large',
  ErrorExceededMessageLimit: 'send_blocked',
  ErrorMessageSubmissionBlocked: 'send_blocked',
  ErrorQuotaExceeded: 'mailbox_full',
};

function codeFor(status, name) {
  if (BY_NAME[name]) return BY_NAME[name];
  if (status === 401) return 'signed_out';
  if (status === 403) return 'forbidden';
  if (status === 404 || status === 410) return 'not_found';
  if (status === 413) return 'too_large';
  if (status === 429 || status === 503) return 'busy';
  return status >= 500 ? 'unavailable' : 'rejected';
}

async function readLimited(response, maxBytes) {
  const chunks = [];
  let size = 0;
  for await (const chunk of response.body ?? []) {
    size += chunk.length;
    if (size > maxBytes) throw mailError('too_large');
    chunks.push(chunk);
  }
  return Buffer.concat(chunks, size);
}

/** The short name of an error. Its text stays unread. */
async function errorName(response) {
  try {
    const { error } = JSON.parse((await readLimited(response, 64 * 1024)).toString('utf8'));
    return String(error?.code ?? '');
  } catch {
    return '';
  }
}

const sleep = (ms, signal) =>
  new Promise((resolve) => {
    const timer = setTimeout(resolve, ms);
    signal?.addEventListener('abort', () => (clearTimeout(timer), resolve()), { once: true });
  });

const plainFetch = (...args) => globalThis.fetch(...args);

/** @param {{ getToken: (how?: { renew?: boolean }) => Promise<{ token: string }>, signal?: AbortSignal }} settings */
export function createGraph({ getToken, signal, fetchImpl = plainFetch }) {
  async function call(method, path, { body, headers = {}, timeoutMs = 60_000, final = false, evenIfCancelled = false } = {}) {
    let { token } = await getToken();
    // Each remedy is tried once.
    const tried = { renew: false, wait: false, otherIds: false };
    for (;;) {
      let response;
      try {
        response = await fetchImpl(BASE + path, {
          method,
          redirect: 'error',
          headers: {
            authorization: `Bearer ${token}`,
            accept: 'application/json',
            ...(tried.otherIds ? { prefer: OTHER_IDS } : {}),
            ...(body === undefined ? {} : { 'content-type': 'application/json' }),
            ...headers,
          },
          body: body === undefined ? undefined : JSON.stringify(body),
          signal: AbortSignal.any([AbortSignal.timeout(timeoutMs), ...(signal && !evenIfCancelled ? [signal] : [])]),
        });
      } catch {
        if (final) throw mailError('unsure');
        throw mailError(signal?.aborted ? 'aborted' : 'unavailable');
      }
      if (response.ok) return response;

      const name = await errorName(response);
      const code = codeFor(response.status, name);
      if (response.status === 401 && !tried.renew) {
        tried.renew = true;
        ({ token } = await getToken({ renew: true }));
        continue;
      }
      // Writes are repeated only when Microsoft says that it did nothing (429).
      const waitSeconds = Number(response.headers.get('retry-after') ?? 1);
      if ((response.status === 429 || (method === 'GET' && response.status >= 500)) && !tried.wait && waitSeconds <= 10) {
        tried.wait = true;
        await sleep(Math.max(0.3, waitSeconds) * 1000, signal);
        continue;
      }
      if (['not_found', 'bad_id'].includes(code) && !tried.otherIds && path.includes('/messages/')) {
        tried.otherIds = true;
        continue;
      }
      throw mailError(final && response.status >= 500 ? 'unsure' : code);
    }
  }

  /** The whole answer. It can still break off in the middle. */
  const readAll = async (response, maxBytes) => {
    try {
      return await readLimited(response, maxBytes);
    } catch (error) {
      throw error instanceof UserError ? error : mailError(signal?.aborted ? 'aborted' : 'unavailable');
    }
  };

  const parse = async (response) => {
    const text = (await readAll(response, JSON_LIMIT)).toString('utf8');
    if (!text) return null;
    try {
      return JSON.parse(text);
    } catch {
      throw mailError('unavailable');
    }
  };

  return {
    /** Turns Microsoft's link to the next page into a path, or null when it points elsewhere. */
    nextPath: (link) => (typeof link === 'string' && link.startsWith(`${BASE}/`) ? link.slice(BASE.length) : null),

    get: async (path, options) => parse(await call('GET', path, options)),
    post: async (path, body, options) => parse(await call('POST', path, { body, ...options })),
    patch: async (path, body, options) => parse(await call('PATCH', path, { body, ...options })),
    /** For sending. Once Microsoft has accepted the email, nothing that comes after may look like a failure. */
    async postFinal(path, body, options) {
      const response = await call('POST', path, { body, ...options, final: true });
      await response.body?.cancel().catch(() => {});
    },
    /** For cleaning up, so it also works after the person has pressed Stop. */
    remove: async (path) => void (await call('DELETE', path, { evenIfCancelled: true, timeoutMs: 20_000 })),

    async download(path, maxBytes) {
      const response = await call('GET', path, { headers: { accept: '*/*' }, timeoutMs: 180_000 });
      if (Number(response.headers.get('content-length') ?? 0) > maxBytes) {
        await response.body?.cancel().catch(() => {});
        throw mailError('too_large');
      }
      return readAll(response, maxBytes);
    },

    /** Sends one slice of a large file. The address itself is the permission, so no token goes there. */
    async putSlice(uploadUrl, slice, start, total) {
      const url = new URL(uploadUrl);
      if (url.protocol !== 'https:' || !UPLOAD_HOST.test(url.hostname)) throw mailError('rejected');
      let response;
      try {
        response = await fetchImpl(url.href, {
          method: 'PUT',
          redirect: 'error',
          headers: {
            'content-type': 'application/octet-stream',
            'content-range': `bytes ${start}-${start + slice.length - 1}/${total}`,
          },
          body: slice,
          signal: AbortSignal.any([AbortSignal.timeout(120_000), ...(signal ? [signal] : [])]),
        });
      } catch {
        throw mailError(signal?.aborted ? 'aborted' : 'unavailable');
      }
      const name = response.ok ? '' : await errorName(response);
      await response.body?.cancel().catch(() => {});
      if (!response.ok) throw mailError(codeFor(response.status, name));
    },
  };
}
