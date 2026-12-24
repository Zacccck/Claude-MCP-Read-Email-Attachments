import assert from 'node:assert/strict';
import { existsSync, mkdirSync, readdirSync, statSync, symlinkSync, utimesSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { hasBrowser, isMicrosoftLink, openLink } from '../src/auth/browser.js';
import { loadConfig } from '../src/config.js';
import { UserError } from '../src/errors.js';
import { createOriginals, safeFileName } from '../src/files/originals.js';
import { createLog } from '../src/log.js';
import { formatPerson, localTime, oneLine, sliceText } from '../src/text.js';
import { describeUpdate, isNewer } from '../src/update.js';
import { connectClaude } from './support/claude.js';
import { CLIENT_ID } from './support/fake-microsoft.js';
import { temporaryFolder } from './support/folders.js';

const config = (t, env = {}, programFolder = temporaryFolder(t)) => loadConfig({ env: { M365_MCP_DATA_DIR: join(programFolder, 'data'), ...env }, programFolder });

test('settings: empty and odd values never stop the start', (t) => {
  const empty = config(t, { M365_CLIENT_ID: '${user_config.m365_client_id}', M365_TENANT_ID: '${user_config.m365_tenant_id}', M365_SEND_MAX_BYTES: '', M365_AUTO_OPEN_BROWSER: 'true', M365_READ_ONLY: 'false' });
  assert.deepEqual(
    { clientId: empty.clientId, fixed: empty.clientIdIsFixed, tenant: empty.tenant, readOnly: empty.readOnly, open: empty.openBrowser, max: empty.maxSendBytes, folders: empty.sendFolders, problems: empty.problems },
    { clientId: '', fixed: false, tenant: 'common', readOnly: false, open: true, max: 25 * 1024 * 1024, folders: [], problems: [] }
  );
  const odd = config(t, { M365_CLIENT_ID: '1234', M365_TENANT_ID: 'my company', M365_SEND_MAX_BYTES: '-5', M365_SIGN_IN: 'magic' });
  assert.equal(odd.problems.length, 2);
  assert.equal(odd.tenant, 'common');
  assert.equal(odd.maxSendBytes, 25 * 1024 * 1024);
  assert.equal(odd.signInMethod, 'auto');
  // An unclear word must not open more than the person wanted.
  const unclear = config(t, { M365_READ_ONLY: 'ja', M365_AUTO_OPEN_BROWSER: 'no' });
  assert.deepEqual([unclear.readOnly, unclear.openBrowser], [true, false]);
  assert.match(unclear.problems.join(), /M365_READ_ONLY has to be true or false/);
});

test('settings: a folder that cannot be written to is not used', { skip: process.platform === 'win32' || process.getuid?.() === 0 }, (t) => {
  const folder = temporaryFolder(t);
  const home = process.env.HOME;
  t.after(() => (process.env.HOME = home));
  process.env.HOME = folder;
  mkdirSync(join(folder, 'locked'), { mode: 0o500 });
  const { dataFolder } = loadConfig({ env: { M365_MCP_DATA_DIR: join(folder, 'locked') }, programFolder: folder });
  assert.equal(dataFolder, join(folder, '.m365-attachment-reader-mcp-local'));
});

test('settings: from the app, and from a .env file', (t) => {
  const folder = temporaryFolder(t);
  writeFileSync(join(folder, '.env'), `# my settings\nM365_CLIENT_ID="${CLIENT_ID}"\nexport M365_TENANT_ID=contoso.com\r\nM365_READ_ONLY = yes\n`);
  const fromFile = config(t, {}, folder);
  assert.deepEqual([fromFile.clientId, fromFile.tenant, fromFile.readOnly], [CLIENT_ID, 'contoso.com', true]);
  const fromApp = config(t, { M365_TENANT_ID: 'organizations', M365_READ_ONLY: 'false', M365_SEND_MAX_BYTES: '999999999999' }, folder);
  assert.deepEqual([fromApp.clientId, fromApp.tenant, fromApp.readOnly, fromApp.maxSendBytes], [CLIENT_ID, 'organizations', false, 150 * 1024 * 1024]);
});

test('without an app ID the steps to get one are shown', async (t) => {
  const { run } = await connectClaude(t, {
    session: {
      hasAppId: () => false,
      status: async () => ({ state: 'not_set_up' }),
      getToken: async () => {
        throw new UserError('not_set_up', 'steps');
      },
    },
  });
  for (const tool of ['begin_auth', 'auth_status', 'health_check']) {
    const { text, isError } = await run(tool);
    assert.notEqual(isError, true);
    assert.match(text, /Signed in: no\n[^]*https:\/\/go\.microsoft\.com[^]*http:\/\/localhost[^]*Application \(client\) ID/);
  }
});

test('sign-in with a code shows the link and the code', async (t) => {
  const waiting = { state: 'waiting', method: 'code', link: 'https://microsoft.com/devicelogin', code: 'ABCD-1234', opened: false, minutesLeft: 14 };
  const asked = [];
  const { run } = await connectClaude(t, { session: { begin: async (how) => void asked.push(how), status: async () => waiting } });
  const { text } = await run('begin_auth', { method: 'device_code' });
  assert.match(text, /Open URL: https:\/\/microsoft\.com\/devicelogin\nEnter code: ABCD-1234\n/);
  assert.deepEqual(asked, [{ method: 'code', appId: undefined, tenantId: undefined }]);
});

test('waits for a page that was opened, but shows a link at once', async (t) => {
  for (const opened of [true, false]) {
    let state = 'waiting';
    const link = 'https://login.microsoftonline.com/x';
    const { run } = await connectClaude(t, {
      session: {
        status: async () => (state === 'waiting' ? { state, method: 'browser', link, opened } : { state, account: 'alice@example.com' }),
        wait: async () => void (state = 'signed_in'),
      },
    });
    const { text } = await run('begin_auth');
    if (opened) assert.match(text, /Signed in: yes/);
    else assert.ok(text.includes(`Signed in: not yet\nThe person has to open this link on this computer, sign in and agree to the permissions.\nOpen URL: ${link}\n`), text);
  }
});

test('health check: what works, what is wrong, and whether there is something newer', async (t) => {
  const { ms, run } = await connectClaude(t, { config: { problems: ['The app ID in the settings is not complete.'], sendFolders: ['/Users/anna/Outgoing'] } });
  const { text } = await run('health_check');
  assert.match(text, /version 1\.2\.3/);
  assert.match(text, /Signed in: yes\nMicrosoft 365 account: alice@example\.com/);
  assert.match(text, /Problem in the settings: The app ID/);
  assert.match(text, /\/Users\/anna\/Outgoing/);
  assert.equal(ms.requests.length, 0); // nobody is asked without being told to
  assert.doesNotMatch(text, /went wrong/);

  // The last problems are part of the answer, so that nobody has to look for the log.
  await run('send_outlook_email', { to: 'bob@example.com', attachments: ['/there/is/no/Salary list.pdf'] });
  const after = (await run('health_check')).text;
  assert.match(after, /last steps that went wrong[^]*\n- \S+Z tool tool=send_outlook_email code=no_file ms=\d+/);
  assert.doesNotMatch(after, /Salary|bob@/);

  const github = (tag) => ms.state.replies.push({ match: (request, url) => url.host === 'api.github.com', reply: () => Response.json({ tag_name: tag }) });
  github('v1.3.0');
  assert.match((await run('health_check', { checkForUpdate: true })).text, /newer version is available: v1\.3\.0/);
  github('v1.2.3');
  assert.match((await run('health_check', { checkForUpdate: true })).text, /This is the newest version/);
  assert.match((await run('health_check', { checkForUpdate: true })).text, /could not be looked up/);
  assert.equal(await describeUpdate('1.0.0', async () => new Response('rate limit', { status: 403 })).then((answer) => /could not be looked up/.test(answer)), true);
});

test('newer means newer', () => {
  for (const [candidate, current, expected] of [['v0.10.0', '0.9.9', true], ['0.3.0', '0.3.0', false], ['0.2.9', '0.3.0', false], ['1.0.0', '0.99.99', true], ['nightly', '0.3.0', false]]) assert.equal(isNewer(candidate, current), expected, candidate);
});

test('only pages of Microsoft are opened, without a shell', async () => {
  for (const link of ['https://login.microsoftonline.com/common/oauth2/v2.0/authorize?a=1&b=2', 'https://microsoft.com/devicelogin', 'https://www.microsoft.com/link']) assert.equal(isMicrosoftLink(link), true, link);
  for (const link of ['http://microsoft.com', 'https://microsoft.com.example.net', 'https://notmicrosoft.com', 'https://microsoft.com@example.net/', 'file:///etc/passwd', 'javascript:alert(1)', '']) assert.equal(isMicrosoftLink(link), false, link);
  const started = [];
  const start = (command, args, options) => {
    started.push([command, args, options.shell]);
    return { once: (event, act) => event === 'spawn' && act(), unref() {} };
  };
  const link = 'https://login.microsoftonline.com/x?a=1&calc.exe';
  assert.equal(await openLink(link, { platform: 'win32', start }), true);
  assert.equal(await openLink('https://example.net', { platform: 'win32', start }), false);
  assert.deepEqual(started, [['rundll32.exe', ['url.dll,FileProtocolHandler', link], undefined]]);
  assert.equal(hasBrowser({ env: {}, platform: 'darwin', inContainer: false }), true);
  assert.equal(hasBrowser({ env: {}, platform: 'linux', inContainer: false }), false);
  assert.equal(hasBrowser({ env: { DISPLAY: ':0' }, platform: 'linux', inContainer: false }), true);
  assert.equal(hasBrowser({ env: { SSH_CONNECTION: 'x' }, platform: 'darwin', inContainer: false }), false);
});

test('the log takes only short codes, stays small, and removes the old one', (t) => {
  const folder = temporaryFolder(t);
  writeFileSync(join(folder, 'debug.log'), 'old log with an address');
  const log = createLog({ folder, now: () => new Date('2026-12-01T00:00:00Z') });
  assert.equal(existsSync(join(folder, 'debug.log')), false);
  log('tool', { tool: 'read_email', code: 'ok', ms: 12.4, subject: 'secret', kind: 'a@b.com' });
  log('tool', { tool: 'Salary list', code: 'some words' });
  assert.deepEqual(readdirSync(folder), ['log.txt']);
  if (process.platform !== 'win32') assert.equal(statSync(join(folder, 'log.txt')).mode & 0o777, 0o600);
  for (let index = 0; index < 9000; index += 1) log('tool', { tool: 'read_email', code: 'ok', ms: index });
  assert.deepEqual(readdirSync(folder).sort(), ['log.old.txt', 'log.txt']);
  assert.ok(statSync(join(folder, 'log.old.txt')).size < 300 * 1024);
});

test('original files: safe names, private, gone after a day', (t) => {
  const folder = join(temporaryFolder(t), 'originals');
  let now = Date.now();
  const originals = createOriginals({ folder, now: () => now });
  const first = originals.keep({ name: 'report.pdf', bytes: Buffer.from('1') });
  const second = originals.keep({ name: 'report.pdf', bytes: Buffer.from('2') });
  assert.notEqual(first, second);
  if (process.platform !== 'win32') {
    assert.equal(statSync(folder).mode & 0o777, 0o700);
    assert.equal(statSync(first).mode & 0o777, 0o600);
  }
  const old = new Date(now - 25 * 3600_000);
  utimesSync(join(first, '..'), old, old);
  originals.cleanUp();
  assert.deepEqual([existsSync(first), existsSync(second)], [false, true]);
  now += 26 * 3600_000;
  originals.cleanUp();
  assert.equal(existsSync(second), false);

  for (const [given, expected] of [['../../etc/passwd', '_.._etc_passwd'], ['a:b*c?.xlsx', 'a_b_c_.xlsx'], ['.hidden', 'hidden'], ['CON.txt', '_CON.txt'], ['', 'attachment'], ['report. ', 'report'], ['合同 2026.docx', '合同 2026.docx'], ['x\u202efdp.exe', 'x fdp.exe']]) {
    assert.equal(safeFileName(given), expected, given);
  }
  if (process.platform !== 'win32') {
    // Somebody else on this computer has put a link in the place of the folder.
    const documents = join(folder, '..', 'Documents');
    mkdirSync(documents);
    writeFileSync(join(documents, 'old.txt'), 'x');
    utimesSync(join(documents, 'old.txt'), old, old);
    symlinkSync(documents, join(folder, '..', 'link'));
    const planted = createOriginals({ folder: join(folder, '..', 'link') });
    planted.cleanUp();
    assert.equal(planted.keep({ name: 'a.txt', bytes: Buffer.from('1') }), '');
    assert.deepEqual(readdirSync(documents), ['old.txt']);
  }

  const long = safeFileName(`${'n'.repeat(400)}.docx`);
  assert.ok(long.length <= 132 && long.endsWith('.docx'));
});

test('small text helpers', () => {
  assert.equal(oneLine(' a\n\tb\u200b '), 'a b');
  assert.equal(formatPerson({ name: '', address: '' }), '(unknown)');
  assert.equal(formatPerson({ name: 'a@b.com', address: 'a@b.com' }), 'a@b.com');
  assert.equal(localTime('nonsense'), '');
  const text = '😀'.repeat(10);
  const { piece, end } = sliceText(text, 0, 5);
  assert.equal(piece, '😀😀');
  assert.equal(sliceText(text, end, 100).piece, '😀'.repeat(8));
});
