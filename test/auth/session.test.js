import assert from 'node:assert/strict';
import { existsSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { createSession } from '../../src/auth/session.js';
import { createNetwork } from '../../src/auth/network.js';
import { createStore } from '../../src/auth/store.js';
import { CLIENT_ID, TENANT, createFakeMicrosoft, homeAccountId, signInWithBrowser } from '../support/fake-microsoft.js';
import { temporaryFolder } from '../support/folders.js';

const CONFIG = { clientId: CLIENT_ID, clientIdIsFixed: true, tenant: 'common', readOnly: false, openBrowser: true, signInMethod: 'auto' };

function setUp(t, { config = {}, folder = temporaryFolder(t), ms = createFakeMicrosoft(), browserHere = true } = {}) {
  const opened = [];
  const logged = [];
  const store = createStore(folder);
  const session = createSession({
    config: { ...CONFIG, ...config },
    store,
    log: (event, fields) => logged.push({ event, ...fields }),
    openLink: async (link) => Boolean(opened.push(link)),
    fetchImpl: (...args) => ms.fetch(...args),
    browserHere,
  });
  return { session, store, folder, ms, opened, logged };
}

test('signs in with the browser and stays signed in after a restart', async (t) => {
  const { session, opened, folder, ms } = setUp(t);
  assert.equal((await session.status()).state, 'signed_out');

  await session.begin();
  const waiting = await session.status();
  assert.equal(waiting.state, 'waiting');
  assert.equal(waiting.method, 'browser');
  assert.equal(waiting.opened, true);
  assert.deepEqual(opened, [waiting.link]);
  const query = new URL(waiting.link).searchParams;
  assert.equal(query.get('client_id'), CLIENT_ID);
  assert.equal(query.get('code_challenge_method'), 'S256');
  assert.match(query.get('scope'), /Mail\.ReadWrite/);
  assert.match(query.get('scope'), /Mail\.Send/);

  const page = await signInWithBrowser(waiting.link);
  assert.match(await page.text(), /signed in/i);
  await session.wait(10_000);
  assert.deepEqual(await session.status(), { state: 'signed_in', account: 'alice@example.com', method: 'browser' });

  const { session: later } = setUp(t, { folder, ms });
  assert.equal((await later.status()).account, 'alice@example.com');
});

test('signs in with a code', async (t) => {
  const { session, ms, opened } = setUp(t);
  ms.state.codeEnteredBy = 'pending';
  await session.begin({ method: 'code' });
  const waiting = await session.status();
  assert.deepEqual({ state: waiting.state, method: waiting.method, link: waiting.link, code: waiting.code }, { state: 'waiting', method: 'code', link: 'https://microsoft.com/devicelogin', code: 'TEST-CODE' });
  assert.equal(opened.length, 1);
  ms.state.codeEnteredBy = 'alice';
  await session.wait(10_000);
  assert.deepEqual(await session.status(), { state: 'signed_in', account: 'alice@example.com', method: 'code' });
});

test('uses codes where no browser can come back, and when the settings say so', async (t) => {
  const ms = createFakeMicrosoft();
  ms.state.codeEnteredBy = 'pending';
  for (const options of [{ browserHere: false }, { config: { signInMethod: 'code' } }]) {
    const { session, opened } = setUp(t, { ms, ...options });
    await session.begin();
    assert.equal((await session.status()).method, 'code');
    assert.equal(opened.length, options.config?.signInMethod ? 1 : 0);
    await session.signOut();
  }
});

test('shows a link when the page should not open by itself', async (t) => {
  const { session, opened } = setUp(t, { config: { openBrowser: false } });
  await session.begin();
  const waiting = await session.status();
  assert.deepEqual([waiting.state, waiting.method, waiting.opened, opened.length], ['waiting', 'browser', false, 0]);
  await signInWithBrowser(waiting.link);
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');
});

test('explains what went wrong, without the words of Microsoft', async (t) => {
  const cases = [
    ['declined', /declined|not agree|cancel/i],
    ['expired', /not finished in time/],
  ];
  for (const [answer, expected] of cases) {
    const { session, ms } = setUp(t);
    ms.state.codeEnteredBy = answer;
    await session.begin({ method: 'code' });
    await session.wait(10_000);
    const status = await session.status();
    assert.equal(status.state, 'signed_out');
    assert.match(status.problem, expected);
    assert.doesNotMatch(status.problem, /SECRET|someone@/);
  }

  const { session } = setUp(t);
  await session.begin();
  const { link } = await session.status();
  const page = await signInWithBrowser(link, { deny: { error: 'access_denied', description: 'AADSTS65004: SECRET-DETAIL someone@example.com' } });
  assert.doesNotMatch(await page.text(), /SECRET|someone@/);
  await session.wait(10_000);
  const status = await session.status();
  assert.equal(status.state, 'signed_out');
  assert.ok(status.problem.length > 20);
  assert.doesNotMatch(status.problem, /SECRET|someone@/);
});

test('an app ID that Microsoft does not know is explained', async (t) => {
  const { session } = setUp(t, { config: { clientId: 'aaaaaaaa-bbbb-4ccc-8ddd-000000000000' } });
  await session.begin({ method: 'code' });
  const { state, problem } = await session.status();
  assert.equal(state, 'signed_out');
  assert.match(problem, /does not know this app ID.*AADSTS700016/);
});

test('takes the app ID from the chat when the settings have none', async (t) => {
  const { session, store } = setUp(t, { config: { clientId: '', clientIdIsFixed: false } });
  assert.equal(session.hasAppId(), false);
  assert.equal((await session.status()).state, 'not_set_up');
  await assert.rejects(session.begin(), { code: 'not_set_up' });
  await assert.rejects(session.begin({ appId: 'my app' }), { code: 'bad_id' });
  await session.begin({ appId: ` ${CLIENT_ID.toUpperCase()} `, method: 'code' });
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');
  assert.equal(store.note().appId, CLIENT_ID);
});

test('takes the tenant of a company from the chat, together with the app ID', async (t) => {
  const company = 'cccccccc-bbbb-4ccc-8ddd-eeeeeeeeeeee';
  const { session, store, folder, ms } = setUp(t, { config: { clientId: '', clientIdIsFixed: false } });
  await assert.rejects(session.begin({ appId: CLIENT_ID, tenantId: 'our company' }), { code: 'bad_tenant' });
  assert.deepEqual(store.note(), {}); // both or none
  await session.begin({ appId: CLIENT_ID, tenantId: ` ${company.toUpperCase()} ` });
  const { link } = await session.status();
  assert.ok(link.startsWith(`https://login.microsoftonline.com/${company}/`), link);
  await signInWithBrowser(link);
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');

  const later = setUp(t, { folder, ms, config: { clientId: '', clientIdIsFixed: false } });
  assert.equal((await later.session.status()).state, 'signed_in');
  await later.session.signOut();
  assert.equal(later.store.note().tenant, company); // it belongs to the app, not to the person

  // The tenant goes with the old app, and the settings come first.
  await later.session.begin({ appId: 'bbbbbbbb-bbbb-4ccc-8ddd-eeeeeeeeeeee', method: 'browser' });
  assert.equal(later.store.note().tenant, undefined);
  assert.match((await later.session.status()).link, /microsoftonline\.com\/common\//);
  const fixed = setUp(t, { config: { tenant: company } });
  await assert.rejects(fixed.session.begin({ tenantId: 'example.com' }), { code: 'fixed_id' });
  fixed.store.addToNote({ tenant: 'example.com' });
  await fixed.session.begin();
  assert.match((await fixed.session.status()).link, new RegExp(company));
});

test('a corrected ID starts anew at once', async (t) => {
  const { session, store } = setUp(t, { config: { clientId: '', clientIdIsFixed: false } });
  const idOf = (link) => new URL(link).searchParams.get('client_id');
  await session.begin({ appId: 'aaaaaaaa-bbbb-4ccc-8ddd-000000000000' }); // Microsoft shows the mistake only on its page
  const wrong = (await session.status()).link;
  await session.begin({ appId: CLIENT_ID });
  const right = (await session.status()).link;
  assert.deepEqual([idOf(wrong), idOf(right)], ['aaaaaaaa-bbbb-4ccc-8ddd-000000000000', CLIENT_ID]);
  await session.begin({ tenantId: 'example.com' });
  const { link } = await session.status();
  assert.ok(link.startsWith('https://login.microsoftonline.com/example.com/'), link);
  await assert.rejects(signInWithBrowser(right)); // the pages from before are closed
  await signInWithBrowser(link);
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');

  // A tenant from the chat belongs to its app: it is not used for another app from the settings.
  const other = setUp(t, { folder: temporaryFolder(t), config: { clientId: 'bbbbbbbb-bbbb-4ccc-8ddd-eeeeeeeeeeee' } });
  other.store.addToNote(store.note());
  await other.session.begin({ method: 'browser' });
  assert.match((await other.session.status()).link, /microsoftonline\.com\/common\//);
  await other.session.signOut();
});

test('asking again does not disturb a sign-in that is under way', async (t) => {
  const { session, opened, ms } = setUp(t);
  ms.state.codeEnteredBy = 'pending';
  await session.begin({ method: 'code' });
  await session.begin();
  const waiting = await session.status();
  assert.deepEqual([waiting.method, waiting.code], ['code', 'TEST-CODE']);
  assert.equal(ms.requests.filter(({ url }) => url.endsWith('/devicecode')).length, 1);
  await session.signOut();

  // Two calls at the same moment show one page, not two.
  opened.length = 0;
  await Promise.all([session.begin({ method: 'browser' }), session.begin({ method: 'browser' })]);
  assert.equal(new Set(opened).size, 1);
  await session.signOut();
});

test('an app ID from the settings cannot be replaced from a chat', async (t) => {
  const { session } = setUp(t);
  await assert.rejects(session.begin({ appId: 'bbbbbbbb-bbbb-4ccc-8ddd-eeeeeeeeeeee' }), { code: 'fixed_id' });
});

test('begin_auth with somebody signed in changes nothing', async (t) => {
  const { session, opened } = setUp(t);
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  opened.length = 0;
  await session.begin();
  assert.equal(opened.length, 0);
  assert.equal((await session.status()).state, 'signed_in');
});

test('signing out removes the sign-in, also for a page that is still open', async (t) => {
  const { session, folder } = setUp(t);
  await session.begin();
  const { link } = await session.status();
  await session.signOut();
  await signInWithBrowser(link).then((page) => page.text(), () => {});
  await new Promise((resolve) => setTimeout(resolve, 300));
  assert.equal((await session.status()).state, 'signed_out');
  assert.equal(existsSync(join(folder, 'msal-cache.json')), false);
  await assert.rejects(signInWithBrowser(link)); // the way back is closed

  await session.begin({ method: 'code' });
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');
  await session.signOut();
  assert.equal((await session.status()).state, 'signed_out');
  assert.equal(existsSync(join(folder, 'msal-cache.json')), false);
  await assert.rejects(session.getToken(), { code: 'signed_out' });
});

test('a sign-out stays, whatever was under way', async (t) => {
  const signedIn = async (folder, ms) => (await setUp(t, { folder, ms }).session.status()).state;
  /** Holds back the next answer of Microsoft until it is let go. */
  const hold = (ms, wanted) => {
    const held = Promise.withResolvers();
    const real = ms.fetch;
    ms.fetch = async (input, init) => {
      if (!wanted(String(init?.body ?? ''))) return real(input, init);
      ms.fetch = real;
      const answer = await real(input, init);
      held.arrived();
      await held.promise;
      return answer;
    };
    const arrived = new Promise((resolve) => (held.arrived = resolve));
    return { letGo: held.resolve, arrived };
  };

  // The sign-in is renewed, here or in another Claude app, while the person signs out.
  for (const sameProgram of [true, false]) {
    const { session, folder, ms } = setUp(t);
    await session.begin({ method: 'code' });
    await session.wait(10_000);
    const renewing = sameProgram ? session : setUp(t, { folder, ms }).session;
    await renewing.status();
    const { letGo, arrived } = hold(ms, (body) => body.includes('grant_type=refresh_token'));
    const renewal = renewing.getToken({ renew: true });
    await arrived;
    await session.signOut();
    letGo();
    await renewal.catch(() => {});
    assert.equal(await signedIn(folder, ms), 'signed_out');
  }

  // The person has just typed the code, but signs out before the answer is here.
  const { session, folder, ms } = setUp(t);
  const { letGo, arrived } = hold(ms, (body) => body.includes('device_code='));
  await session.begin({ method: 'code' });
  await arrived;
  await session.signOut();
  letGo();
  await new Promise((resolve) => setTimeout(resolve, 300));
  assert.equal(await signedIn(folder, ms), 'signed_out');
  assert.equal(existsSync(join(folder, 'msal-cache.json')), false);
});

test('a sign-out in one Claude app is noticed by the other', async (t) => {
  const { session, folder, ms } = setUp(t);
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  const { session: other } = setUp(t, { folder, ms });
  assert.equal((await other.status()).state, 'signed_in');
  await session.signOut();
  assert.equal((await other.status()).state, 'signed_out');
});

test('never switches to another account by itself', async (t) => {
  const { session, ms, store } = setUp(t);
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  assert.equal(store.note().account, homeAccountId('alice'));

  // Bob signs in with an older program that shares the folder, and Alice's sign-in ends.
  const library = await import('@azure/msal-node');
  const app = new library.PublicClientApplication({ auth: { clientId: CLIENT_ID, authority: 'https://login.microsoftonline.com/common' }, cache: { cachePlugin: store.cachePlugin }, system: { networkClient: createNetwork({ AuthError: library.AuthError, fetchImpl: ms.fetch }) } });
  const alice = [...(await app.getTokenCache().getAllAccounts())];
  assert.equal(alice.length, 1);
  ms.revokeEverything();
  ms.state.codeEnteredBy = 'bob';
  await app.acquireTokenByDeviceCode({ scopes: ['User.Read', 'Mail.ReadWrite', 'Mail.Send'], deviceCodeCallback() {} });
  assert.equal((await app.getTokenCache().getAllAccounts()).length, 2);

  await assert.rejects(session.getToken({ renew: true }), { code: 'signed_out' });
});

test('an update from an older version keeps the sign-in, and the right one of several accounts', async (t) => {
  // Older versions kept everybody who had ever signed in, in the order of their sign-ins, and no
  // note about who was the last one. Here that is first a personal account, then one at work.
  const folder = temporaryFolder(t);
  const ms = createFakeMicrosoft();
  ms.state.accessLifetime = 60; // as good as over, like on the next morning
  const file = join(folder, 'msal-cache.json');
  const cachePlugin = {
    beforeCacheAccess: async ({ tokenCache }) => void (existsSync(file) && tokenCache.deserialize(readFileSync(file, 'utf8'))),
    afterCacheAccess: async ({ tokenCache, cacheHasChanged }) => void (cacheHasChanged && writeFileSync(file, tokenCache.serialize())),
  };
  const library = await import('@azure/msal-node');
  const old = new library.PublicClientApplication({ auth: { clientId: CLIENT_ID, authority: 'https://login.microsoftonline.com/common' }, cache: { cachePlugin }, system: { networkClient: createNetwork({ AuthError: library.AuthError, fetchImpl: ms.fetch }) } });
  for (const user of ['carla', 'alice']) {
    ms.state.codeEnteredBy = user;
    await old.acquireTokenByDeviceCode({ scopes: ['User.Read', 'Mail.ReadWrite', 'Mail.Send'], deviceCodeCallback() {} });
  }
  assert.deepEqual((await old.getTokenCache().getAllAccounts()).map(({ username }) => username), ['carla@example.com', 'alice@example.com']);
  const before = readFileSync(file, 'utf8');

  // The settings name the company, so the account at work comes first.
  const work = setUp(t, { folder, ms, config: { tenant: TENANT } });
  assert.deepEqual(await work.session.status(), { state: 'signed_in', account: 'alice@example.com', method: 'code' });
  assert.equal(work.opened.length, 0);
  const { session: later } = setUp(t, { folder, ms });
  assert.equal((await later.status()).account, 'alice@example.com');

  // The settings name nobody: the first account whose sign-in still works.
  const other = temporaryFolder(t);
  writeFileSync(join(other, 'msal-cache.json'), before);
  ms.revoke('carla');
  const nobody = setUp(t, { folder: other, ms });
  assert.equal((await nobody.session.status()).account, 'alice@example.com');
});

test('a new sign-in replaces the old account', async (t) => {
  const { session, ms, folder } = setUp(t);
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  ms.revokeEverything();
  ms.state.codeEnteredBy = 'bob';
  await assert.rejects(session.getToken({ renew: true }), { code: 'signed_out' });
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  // The old access token of Alice is still in the file until Bob is there.
  const { account } = await session.status();
  assert.equal(account, 'bob@example.com');
  assert.doesNotMatch(readFileSync(join(folder, 'msal-cache.json'), 'utf8'), /alice@example\.com/);
});

test('keeps the sign-in private and says so when there is no connection', async (t) => {
  const { session, folder, ms, logged } = setUp(t);
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  if (process.platform !== 'win32') {
    assert.equal(statSync(join(folder, 'msal-cache.json')).mode & 0o777, 0o600);
    assert.equal(statSync(join(folder, 'sign-in.json')).mode & 0o777, 0o600);
  }
  assert.doesNotMatch(JSON.stringify(logged), /alice|TEST-CODE|FAKE|SECRET/);

  ms.fetch = async () => {
    throw new TypeError('fetch failed');
  };
  await assert.rejects(session.getToken({ renew: true }), { code: 'offline' });
  await assert.rejects(session.begin(), { code: 'offline' });
  assert.equal((await session.status()).state, 'signed_in'); // the saved token is still good
});

test('a gap in the connection does not end the wait for a code', async (t) => {
  const { session, ms } = setUp(t);
  ms.state.codeEnteredBy = 'pending';
  await session.begin({ method: 'code' });
  const real = ms.fetch;
  const gaps = [() => Promise.reject(new TypeError('fetch failed')), async () => Response.json({ error: 'temporarily_unavailable', error_codes: [90033] }, { status: 503 })];
  for (const gap of gaps) {
    ms.fetch = gap;
    await new Promise((resolve) => setTimeout(resolve, 1300));
    assert.equal((await session.status()).state, 'waiting');
  }
  ms.fetch = real;
  ms.state.codeEnteredBy = 'alice';
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');
});

test('trouble at Microsoft is not a sign-out, and never opens another mailbox', async (t) => {
  // Two people have signed in with an older version, which kept them all.
  const { store, ms, session, folder } = setUp(t);
  const library = await import('@azure/msal-node');
  const older = new library.PublicClientApplication({ auth: { clientId: CLIENT_ID, authority: 'https://login.microsoftonline.com/common' }, cache: { cachePlugin: store.cachePlugin }, system: { networkClient: createNetwork({ AuthError: library.AuthError, fetchImpl: ms.fetch }) } });
  ms.state.accessLifetime = 1; // out of date at once, so that it has to be renewed
  for (const user of ['alice', 'bob']) {
    ms.state.codeEnteredBy = user;
    await older.acquireTokenByDeviceCode({ scopes: ['User.Read', 'Mail.ReadWrite', 'Mail.Send'], deviceCodeCallback() {} });
  }
  const real = ms.fetch;
  for (const status of [429, 500, 503]) {
    let once = true;
    ms.fetch = async (...args) => {
      if (!once) return real(...args);
      once = false;
      return Response.json({ error: 'temporarily_unavailable', error_description: 'SECRET-DETAIL', error_codes: [90033] }, { status });
    };
    await assert.rejects(session.getToken({ renew: true }), { code: 'offline' });
    assert.equal(store.note().account, undefined);
  }
  ms.fetch = real;
  assert.equal((await setUp(t, { folder, ms }).session.getToken()).account, 'alice@example.com');
});

test('a damaged file of the sign-in means signed out, not broken', async (t) => {
  const { session, folder } = setUp(t);
  writeFileSync(join(folder, 'msal-cache.json'), '{"Account": {"half');
  writeFileSync(join(folder, 'sign-in.json'), '');
  assert.equal((await session.status()).state, 'signed_out');
  await session.begin({ method: 'code' });
  await session.wait(10_000);
  assert.equal((await session.status()).state, 'signed_in');
});

test('read-only asks for reading only', async (t) => {
  const { session } = setUp(t, { config: { readOnly: true } });
  await session.begin();
  const scope = new URL((await session.status()).link).searchParams.get('scope');
  assert.match(scope, /Mail\.Read(\s|$)/);
  assert.doesNotMatch(scope, /ReadWrite|Send/);
  await session.signOut();
});
