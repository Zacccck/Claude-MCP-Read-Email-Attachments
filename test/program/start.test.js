import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/client';
import { StdioClientTransport } from '@modelcontextprotocol/client/stdio';
import { idFrom, factsFrom } from '../support/claude.js';
import { CLIENT_ID, signInWithBrowser } from '../support/fake-microsoft.js';
import { temporaryFolder } from '../support/folders.js';
import { seconds } from '../support/seconds.js';

// Starts the whole program, the way a Claude app does. OUTLOOK_ATTACHMENTS_PROGRAM can name
// another server.mjs, so that the packed extension goes through the same tests.

const program = process.env.OUTLOOK_ATTACHMENTS_PROGRAM ?? fileURLToPath(new URL('../../server.mjs', import.meta.url));
const fakeInternet = new URL('../support/fake-fetch.mjs', import.meta.url).href;

function environment(folder, extra = {}) {
  const env = { PATH: process.env.PATH, HOME: folder, USERPROFILE: folder, LOCALAPPDATA: folder, TMPDIR: folder, TEMP: folder, TMP: folder, SystemRoot: process.env.SystemRoot, M365_CLIENT_ID: CLIENT_ID, M365_AUTO_OPEN_BROWSER: 'false', ...extra };
  return Object.fromEntries(Object.entries(env).filter(([, value]) => value !== undefined));
}

async function start(t, { env, era = 'legacy', folder = temporaryFolder(t) } = {}) {
  const client = new Client({ name: 'test', version: '1' }, { versionNegotiation: { mode: era } });
  const errors = [];
  client.onerror = (error) => errors.push(error);
  await client.connect(new StdioClientTransport({ command: process.execPath, args: ['--import', fakeInternet, program], env: environment(folder, { FAKE_SENT_FILE: join(folder, 'sent.jsonl'), ...env }), stderr: 'pipe' }));
  t.after(() => client.close());
  const run = async (name, args = {}) => {
    const result = await client.callTool({ name, arguments: args }, { timeout: 100_000 });
    return { ...result, text: result.content.filter((part) => part.type === 'text').map((part) => part.text).join('\n') };
  };
  return { client, folder, run, errors };
}

for (const era of ['legacy', 'auto', { pin: '2026-07-28' }]) {
  test(`the program answers Claude apps of every age (${JSON.stringify(era)})`, async (t) => {
    const { client, run, errors } = await start(t, { era });
    assert.equal((await client.listTools()).tools.length, 10);
    assert.match((await run('health_check')).text, /Signed in: no/);
    assert.deepEqual(errors, []);
  });
}

test('starts without any setting and explains the setup', async (t) => {
  const { run } = await start(t, { env: { M365_CLIENT_ID: undefined } });
  assert.match((await run('begin_auth')).text, /not set up yet[^]*App registrations/);
});

test('the whole way: sign in with a code, find, read, send', async (t) => {
  const { run, folder } = await start(t);
  assert.match((await run('begin_auth', { method: 'code' })).text, /Open URL: https:\/\/microsoft\.com\/devicelogin\nEnter code: TEST-CODE/);
  assert.match((await run('auth_status')).text, /Signed in: yes\nMicrosoft 365 account: alice@example\.com/);

  const list = await run('search_messages', { words: 'prices' });
  assert.match(list.text, /1\. Offer for next quarter/);
  const messageId = idFrom(list.text, 'Message ID');
  const email = await run('read_email', { messageId });
  assert.match(email.text, /the prices are in the ZIP file/);
  const ids = Object.fromEntries([...email.text.matchAll(/^\d+\. (.+) - .+\n {3}Attachment ID: (\S+)$/gm)].map((match) => [match[1], match[2]]));

  const open = async (name, args) => (await run('read_email_attachment', { messageId, attachmentId: ids[name], ...args })).text;
  const archive = await open('offer.zip');
  assert.match(archive, /Paper towels,12\.50/);
  assert.match(archive, /Delivery within 10 days/);
  assert.match(await open('offer.zip', { path: 'Offer/invoice.pdf' }), /Stapler\s+8\.25/);
  assert.match(await open('scan.pdf'), /Stapler\s+8\.25\s+8\.25/); // text recognition
  assert.match(await open('letter.docx'), /Example Corp/);
  assert.match(await open('book.xls'), /### Sheet: /);
  assert.match(await open('old message.msg'), /Text of the message/);

  const saved = /hostTempPath: (.+)/.exec(archive)[1];
  assert.equal(readFileSync(saved).subarray(0, 2).toString(), 'PK');
  assert.ok(saved.startsWith(folder));

  const report = join(folder, 'report.txt');
  writeFileSync(report, 'numbers');
  const sent = await run('send_outlook_email', { to: 'bob@example.com', subject: 'Report', body: 'Here it is', attachments: [report], send_now: true });
  assert.equal(factsFrom(sent.text).action, 'sent');
  assert.deepEqual(JSON.parse(readFileSync(join(folder, 'sent.jsonl'), 'utf8')).files, [{ name: 'report.txt', size: 7 }]);

  const data = join(folder, `${process.platform === 'win32' ? '' : '.'}m365-attachment-reader-mcp-local`);
  assert.ok(existsSync(join(data, 'msal-cache.json')));
  assert.match((await run('sign_out')).text, /Signed out/);
  assert.equal(existsSync(join(data, 'msal-cache.json')), false);
  assert.match((await run('list_recent_messages')).text, /Nobody is signed in/);
  assert.doesNotMatch(readFileSync(join(data, 'log.txt'), 'utf8'), /alice|bob|offer|report|AAMk/i);
});

test('the sign-in is kept for the next start', async (t) => {
  const { run, client, folder } = await start(t);
  await run('begin_auth', { method: 'code' });
  assert.match((await run('auth_status')).text, /Signed in: yes/);
  await client.close();
  const again = await start(t, { folder });
  assert.match((await again.run('auth_status')).text, /Signed in: yes\nMicrosoft 365 account: alice@example\.com/);
  assert.match((await again.run('list_recent_messages')).text, /Offer for next quarter/);
});

test('the whole way: sign in with the browser', async (t) => {
  const { run } = await start(t);
  // Pages do not open by themselves here, so the link comes at once.
  const link = /Open URL: (https:\/\/login\.microsoftonline\.com\S+)/.exec((await run('begin_auth', { method: 'browser' })).text)[1];
  assert.match(await (await signInWithBrowser(link)).text(), /You are signed in/);
  assert.match((await run('auth_status')).text, /Signed in: yes/);
  assert.match((await run('list_recent_messages')).text, /Offer for next quarter/);
});

test('leaves no half-finished draft when Claude is closed in the middle', async (t) => {
  const folder = temporaryFolder(t);
  const stuck = join(folder, 'upload.txt');
  const { run, client } = await start(t, { folder, env: { FAKE_STUCK_UPLOAD: stuck } });
  await run('begin_auth', { method: 'code' });
  await run('auth_status');
  writeFileSync(join(folder, 'large.bin'), Buffer.alloc(8 * 1024 * 1024));
  const sending = run('send_outlook_email', { to: 'bob@example.com', subject: 'Big', attachments: [join(folder, 'large.bin')], send_now: true });
  const cut = assert.rejects(sending);
  for (let waited = 0; waited < seconds(5) && !existsSync(stuck); waited += 50) await new Promise((resolve) => setTimeout(resolve, 50));
  assert.equal(readFileSync(stuck, 'utf8'), 'on its way');
  await client.close();
  await cut;
  assert.equal(readFileSync(stuck, 'utf8'), '0 drafts');
});

test('ends when Claude goes away, also in the middle of a sign-in', async (t) => {
  const folder = temporaryFolder(t);
  const child = spawn(process.execPath, ['--import', fakeInternet, program], { env: environment(folder), stdio: ['pipe', 'pipe', 'pipe'] });
  let output = '';
  let complaints = '';
  child.stdout.on('data', (data) => (output += data));
  child.stderr.on('data', (data) => (complaints += data));
  const say = (message) => child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', ...message })}\n`);
  say({ id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'test', version: '1' } } });
  say({ method: 'notifications/initialized' });
  child.stdin.write('this is not JSON\n');
  say({ id: 2, method: 'tools/call', params: { name: 'begin_auth', arguments: { method: 'browser' } } });
  await new Promise((resolve) => setTimeout(resolve, 2000));
  const ended = new Promise((resolve) => child.once('exit', resolve));
  child.stdin.end();
  const code = await Promise.race([ended, new Promise((resolve) => setTimeout(resolve, seconds(5), 'still running'))]);
  child.kill();
  assert.equal(code, 0);
  for (const line of output.trim().split('\n')) assert.equal(JSON.parse(line).jsonrpc, '2.0'); // nothing but the protocol
  assert.equal(complaints, '');
});
