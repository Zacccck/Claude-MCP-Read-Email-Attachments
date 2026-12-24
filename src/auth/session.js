import { request as httpRequest } from 'node:http';
import { SHARED_CLIENT_ID, cleanTenant, isClientId } from '../config.js';
import { UserError } from '../errors.js';
import { errorCode } from '../log.js';
import { hasBrowser } from './browser.js';
import { DONE_PAGE, FAILED_PAGE, OFFLINE, SETUP_STEPS, errorNumber, explainSignInError, isOffline } from './messages.js';
import { createNetwork } from './network.js';

// The Microsoft sign-in of the one person who uses this computer. There are two ways:
// "browser" opens Microsoft's page and gets the answer back by itself; "code" shows a
// short code to type in on any device. The password never comes near this program.

const FULL_ACCESS = ['User.Read', 'Mail.ReadWrite', 'Mail.Send'];
const READ_ACCESS = ['User.Read', 'Mail.Read'];
const MINUTE = 60_000;
const BROWSER_MINUTES = 15;

const SIGNED_OUT = 'Nobody is signed in to Microsoft 365. Call begin_auth to start the sign-in.';

// Loaded when it is needed: most starts of this program never get that far.
const loadLibrary = async () => {
  const library = await import('@azure/msal-node');
  return library.PublicClientApplication ? library : library.default;
};

const after = (ms) => new Promise((resolve) => setTimeout(resolve, ms).unref());

/**
 * Ends the wait for a sign-in page. The library has no way to stop, but it stops when an
 * error arrives at its address on this computer. A page left open can then do nothing more.
 */
function closePage(link, reason) {
  const query = new URL(link).searchParams;
  const answer = new URLSearchParams({ error: reason, state: query.get('state') }).toString();
  const { port } = new URL(query.get('redirect_uri'));
  const headers = { 'content-type': 'application/x-www-form-urlencoded', 'content-length': answer.length };
  httpRequest({ host: '127.0.0.1', port, method: 'POST', path: '/', headers, agent: false }, (response) => response.resume())
    .on('error', () => {})
    .end(answer);
}

export function createSession({ config, store, log, openLink, fetchImpl, browserHere = hasBrowser() }) {
  const scopes = config.readOnly ? READ_ACCESS : FULL_ACCESS;
  let library = null;
  let app = null; // the Microsoft client for one app ID and tenant
  let flow = null; // a sign-in that waits for the person
  let problem = ''; // why the last sign-in failed
  /** Accounts that Microsoft has just turned down. Their saved token may look valid for another hour. */
  const doubtful = new Set();

  const appId = () => config.clientId || store.note().appId || SHARED_CLIENT_ID;
  /** "common" is what the settings say when nobody has touched them. */
  function tenant() {
    const note = store.note();
    return (config.tenant === 'common' && note.appId === appId() && note.tenant) || config.tenant;
  }

  async function client() {
    const id = appId();
    if (!id) throw new UserError('not_set_up', SETUP_STEPS);
    const authority = `https://login.microsoftonline.com/${tenant()}`;
    if (app?.id !== id || app.authority !== authority) {
      library ??= await loadLibrary();
      const { PublicClientApplication, AuthError } = library;
      app = {
        id,
        authority,
        msal: new PublicClientApplication({
          auth: { clientId: id, authority },
          cache: { cachePlugin: store.cachePlugin },
          system: { networkClient: createNetwork({ AuthError, fetchImpl }), loggerOptions: { loggerCallback() {}, piiLoggingEnabled: false } },
        }),
      };
    }
    return app.msal;
  }

  /** The saved accounts worth trying. Once an account is known, never a different one: that would be another mailbox. */
  async function savedAccounts(msal) {
    const all = await msal.getTokenCache().getAllAccounts();
    const known = all.filter((account) => account.homeAccountId === store.note().account);
    if (known.length) return known;
    const own = tenant();
    const ofTenant = (account) => account.tenantId === own || String(account.homeAccountId).includes(own);
    return [...all.filter(ofTenant), ...all.filter((account) => !ofTenant(account))];
  }

  /** A valid token for the mailbox, renewed without the person when needed. */
  async function getToken({ renew = false } = {}) {
    const msal = await client();
    let last = null;
    for (const account of await savedAccounts(msal)) {
      const { homeAccountId } = account;
      const forceRefresh = renew || doubtful.has(homeAccountId);
      try {
        const result = await msal.acquireTokenSilent({ account, scopes, forceRefresh });
        doubtful.delete(homeAccountId);
        // A sign-in from before version 0.3.0 was always made with a code.
        store.addToNote({ account: homeAccountId, method: store.note().method ?? 'code' });
        return { token: result.accessToken, account: String(account.username ?? '') };
      } catch (error) {
        if (isOffline(error)) throw new UserError('offline', OFFLINE);
        log('token_failed', { code: errorCode(error), kind: errorNumber(error) });
        doubtful.add(homeAccountId);
        last = error;
      }
    }
    if (flow) throw new UserError('waiting', 'The sign-in to Microsoft 365 is not finished yet. When the person has finished it, call auth_status.');
    throw new UserError(
      'signed_out',
      last ? 'Microsoft asks for a new sign-in, for example after a password change or a long pause. Call begin_auth.' : SIGNED_OUT
    );
  }

  function chooseMethod(wanted) {
    if (wanted) return wanted;
    if (config.signInMethod !== 'auto') return config.signInMethod;
    const { method } = store.note();
    if (method) return method;
    // The app registration of an older version may know codes only.
    if (store.hasCache()) return 'code';
    return browserHere ? 'browser' : 'code';
  }

  async function finish(done, result, msal) {
    const cache = msal.getTokenCache();
    if (done.cancelled && store.note().account !== result.account.homeAccountId) {
      // Too late: the person has signed out or started anew in the meantime.
      await cache.removeAccount(result.account);
      if (!(await cache.getAllAccounts()).length) store.forgetSignIn();
      return;
    }
    doubtful.clear();
    store.addToNote({ account: result.account.homeAccountId, method: done.method });
    // One person, one mailbox: a new sign-in replaces an older one.
    for (const account of await cache.getAllAccounts()) {
      if (account.homeAccountId !== result.account.homeAccountId) await cache.removeAccount(account);
    }
    problem = '';
    if (flow === done) flow = null;
    log('signed_in', { method: done.method });
  }

  function start(msal, method) {
    const own = { msal, method, link: '', code: '', opened: false, cancelled: false, endsAt: Date.now() + BROWSER_MINUTES * MINUTE, cancel() {} };
    const ready = Promise.withResolvers();
    let request;
    if (method === 'browser') {
      own.cancel = (reason = 'cancelled') => {
        own.cancelled = true;
        if (own.link) closePage(own.link, reason);
      };
      setTimeout(() => own.cancel('timed_out'), BROWSER_MINUTES * MINUTE).unref();
      request = msal.acquireTokenInteractive({
        scopes,
        prompt: 'select_account',
        successTemplate: DONE_PAGE,
        errorTemplate: FAILED_PAGE,
        openBrowser: async (link) => {
          if (own.cancelled) throw new Error('cancelled');
          own.link = link;
          own.opened = config.openBrowser && (await openLink(link));
          ready.resolve();
        },
      });
    } else {
      const options = {
        scopes,
        deviceCodeCallback: async (answer) => {
          own.link = answer.verificationUri;
          own.code = answer.userCode;
          own.endsAt = Date.now() + answer.expiresIn * 1000;
          own.opened = config.openBrowser && browserHere && (await openLink(own.link));
          ready.resolve();
        },
      };
      own.cancel = () => {
        own.cancelled = true;
        options.cancel = true;
      };
      request = msal.acquireTokenByDeviceCode(options);
    }
    flow = own;
    own.done = request
      .then((result) => finish(own, result, msal))
      .catch((error) => {
        log('sign_in_failed', { method, code: errorCode(error), kind: errorNumber(error) });
        if (flow !== own) return;
        flow = null;
        problem = explainSignInError(error);
      })
      .finally(ready.resolve);
    return ready.promise;
  }

  /** Waits until the person has finished the sign-in, but not longer than `ms`. */
  const wait = async (ms) => {
    if (flow) await Promise.race([flow.done, after(ms)]);
  };

  /** Keeps the IDs that somebody pasted into the chat. The settings come first. */
  function keepIds(givenId, givenTenant) {
    const id = String(givenId ?? '').trim().toLowerCase();
    if (id && !isClientId(id)) {
      throw new UserError('bad_id', 'This is not an app ID. It has 36 characters and looks like 1a2b3c4d-1234-1234-1234-1a2b3c4d5e6f. On the page of the app it is called "Application (client) ID".');
    }
    if (id && config.clientIdIsFixed && id !== config.clientId) {
      throw new UserError('fixed_id', 'A different app ID is set in the settings of this extension. Change it there.');
    }
    const place = cleanTenant(givenTenant);
    if (givenTenant && !place) {
      throw new UserError('bad_tenant', 'This is not a tenant ID. It has 36 characters like the app ID. On the page of the app it is called "Directory (tenant) ID".');
    }
    if (place && config.tenant !== 'common' && place !== config.tenant) {
      throw new UserError('fixed_id', 'A different tenant is set in the settings of this extension. Change it there.');
    }
    if (!id && !place) return;
    // The tenant belongs to the app: with a new app ID, the old one is forgotten.
    const app = id || appId() || undefined;
    const known = store.note();
    store.addToNote({ appId: app, tenant: place || (known.appId === app ? known.tenant : undefined) });
  }

  /** Starts a sign-in, or brings back the page of one that is still waiting. */
  async function beginNow({ method: wanted, appId: givenId, tenantId } = {}) {
    keepIds(givenId, tenantId);
    const msal = await client();
    const method = chooseMethod(wanted ?? flow?.method);
    // With another ID there is another client, and a page for the old one is of no use.
    if (flow && (flow.msal !== msal || flow.method !== method || Date.now() > flow.endsAt)) {
      flow.cancel();
      flow = null;
    }
    if (flow) {
      if (config.openBrowser && browserHere) flow.opened = await openLink(flow.link);
      return;
    }
    try {
      // Somebody may be signed in already. Microsoft is asked, because a saved token can be out of date.
      await getToken({ renew: true });
      return;
    } catch (error) {
      if (error.code === 'offline') throw error;
    }
    problem = '';
    await Promise.race([start(msal, method), after(30_000)]);
  }

  /** One after the other: two calls at the same moment must not open two pages. */
  let before = Promise.resolve();
  function begin(given) {
    const now = before.then(() => beginNow(given));
    before = now.catch(() => {});
    return now;
  }

  /** What to tell the person about the sign-in right now. */
  async function status() {
    if (!appId()) return { state: 'not_set_up' };
    try {
      const { account } = await getToken();
      return { state: 'signed_in', account, method: store.note().method };
    } catch (error) {
      if (error.code === 'offline') return { state: 'offline' };
    }
    if (flow && Date.now() < flow.endsAt) {
      const { method, link, code, opened, endsAt } = flow;
      return { state: 'waiting', method, link, code, opened, minutesLeft: Math.max(1, Math.round((endsAt - Date.now()) / MINUTE)) };
    }
    return { state: 'signed_out', problem };
  }

  /** Removes the sign-in from this computer. */
  async function signOut() {
    flow?.cancel();
    flow = null;
    problem = '';
    store.forgetSignIn();
    app = null;
    log('signed_out');
  }

  return { begin, wait, status, getToken, signOut, hasAppId: () => Boolean(appId()) };
}
