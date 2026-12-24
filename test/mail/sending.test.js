import assert from 'node:assert/strict';
import { mkdirSync, symlinkSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join } from 'node:path';
import { test } from 'node:test';
import { checkOutgoingFile, isOnServer } from '../../src/files/outgoing.js';
import { toAddresses } from '../../src/tools/send.js';
import { PEOPLE } from '../support/fake-microsoft.js';
import { connectClaude, factsFrom } from '../support/claude.js';
import { temporaryFolder } from '../support/folders.js';

const MB = 1024 * 1024;
const bytes = (size) => Buffer.alloc(size, 'outlook ');
const addressesOf = (list) => list.map((item) => item.emailAddress.address);

/** Claude, plus a folder with files of the person. */
async function setUp(t, options) {
  const claude = await connectClaude(t, options);
  const documents = join(claude.folder, 'Documents');
  mkdirSync(documents);
  const file = (name, content) => {
    const path = join(documents, name);
    writeFileSync(path, content);
    return path;
  };
  return { ...claude, documents, file };
}

test('saves a draft unless it is told to send', async (t) => {
  const { ms, run, file } = await setUp(t);
  const answer = await run('send_outlook_email', { to: 'bob@example.com', subject: 'Report', body: 'Hi Bob', attachments: [file('Report 2026.pdf', '%PDF-1.7 test')] });
  assert.match(answer.text, /^Saved as a draft in Outlook\. Nothing was sent\.\nTo: bob@example\.com\nSubject: Report\nAttachments: Report 2026\.pdf \(1 KB\)\n/);
  const facts = factsFrom(answer.text);
  assert.equal(facts.action, 'draft_created');
  assert.match(answer.text, /"action":"draft_created"/);
  assert.equal(ms.sent.length, 0);
  const draft = ms.boxes.alice.get(facts.draftId);
  assert.equal(draft.isDraft, true);
  assert.equal(draft.body.content, 'Hi Bob');
  assert.deepEqual(draft.attachments.map(({ name, contentType }) => [name, contentType]), [['Report 2026.pdf', 'application/pdf']]);
  assert.equal(draft.attachments[0].bytes.toString(), '%PDF-1.7 test');
});

test('sends at once when asked to', async (t) => {
  const { ms, run, file } = await setUp(t);
  const answer = await run('send_outlook_email', {
    to: 'Bob Example <bob@example.com>; "Smith, Carol" <carol@example.com>',
    cc: ['dave@example.com', 'BOB@example.com'],
    bcc: 'erin@example.com',
    subject: 'Report',
    body: '<b>Hi</b>',
    bodyType: 'HTML',
    attachments: [file('a.csv', 'a,b'), file('b.txt', 'text')],
    send_now: true,
  });
  assert.match(answer.text, /^The email was sent\./);
  assert.match(answer.text, /"action":"sent"/);
  assert.deepEqual(factsFrom(answer.text), { action: 'sent', subject: 'Report', recipientCount: 5, attachmentCount: 2, savedToSentItems: true });
  assert.equal(ms.sent.length, 1);
  const [email] = ms.sent;
  assert.deepEqual(addressesOf(email.toRecipients), ['bob@example.com', 'carol@example.com']);
  assert.deepEqual(addressesOf(email.ccRecipients), ['dave@example.com', 'BOB@example.com']);
  assert.deepEqual(addressesOf(email.bccRecipients), ['erin@example.com']);
  assert.deepEqual(email.body, { contentType: 'html', content: '<b>Hi</b>' });
  assert.equal(email.savedCopy, true);
  assert.equal([...ms.boxes.alice.values()].length, 0); // no draft is left

  await run('send_outlook_email', { to: 'bob@example.com', subject: 'Quiet', send_now: true, save_to_sent: false });
  assert.equal(ms.sent[1].savedCopy, false);
});

test('large files go up in slices', async (t) => {
  const { ms, run, file } = await setUp(t);
  const files = [file('small.bin', bytes(100)), file('middle.bin', bytes(2.9 * MB)), file('large.bin', bytes(9 * MB + 17))];
  const answer = await run('send_outlook_email', { to: 'bob@example.com', subject: 'Big', attachments: files, send_now: true });
  assert.match(answer.text, /"action":"sent"/);
  const sizes = Object.fromEntries(ms.sent[0].attachments.map((item) => [item.name, item.bytes.length]));
  assert.deepEqual(sizes, { 'small.bin': 100, 'middle.bin': Math.floor(2.9 * MB), 'large.bin': 9 * MB + 17 });
  assert.ok(ms.sent[0].attachments.find((item) => item.name === 'large.bin').bytes.equals(bytes(9 * MB + 17)));

  const noCopy = await run('send_outlook_email', { to: 'bob@example.com', subject: 'Big', attachments: files, send_now: true, save_to_sent: false });
  assert.equal(noCopy.isError, true);
  assert.match(noCopy.text, /always keeps a copy.*Nothing was sent/);
  assert.equal(ms.sent.length, 1);
});

test('an email never goes out without its files', async (t) => {
  const { ms, run, file } = await setUp(t);
  const large = file('large.bin', bytes(8 * MB));
  ms.state.replies.push({ match: (request, url) => url.host === 'outlook.office.com' && request.headers.get('content-range').startsWith('bytes 3932160-'), reply: () => ms.graphError(500, 'Broken') });
  const answer = await run('send_outlook_email', { to: 'bob@example.com', subject: 'Big', attachments: [large], send_now: true });
  assert.equal(answer.isError, true);
  assert.match(answer.text, /Nothing was sent/);
  assert.equal(ms.sent.length, 0);
  assert.equal(ms.boxes.alice.size, 0); // the unfinished draft is gone
});

test('is honest when Microsoft does not confirm', async (t) => {
  const { ms, run } = await setUp(t);
  const send = () => run('send_outlook_email', { to: 'bob@example.com', subject: 'Hi', send_now: true });
  const cases = [
    [() => ms.graphError(503, 'x'), /did not confirm.*Sent Items/],
    [() => Promise.reject(new TypeError('fetch failed')), /did not confirm.*Sent Items/],
    [() => ms.graphError(400, 'ErrorInvalidRecipients'), /did not accept one of the addresses/],
    [() => ms.graphError(403, 'ErrorSendAsDenied'), /does not allow/],
    [() => ms.graphError(400, 'ErrorMessageSizeExceeded'), /larger than/],
  ];
  for (const [reply, expected] of cases) {
    ms.state.replies.push({ match: (request, url) => url.pathname.endsWith('/sendMail'), reply });
    const answer = await send();
    assert.equal(answer.isError, true);
    assert.match(answer.text, expected);
  }
  assert.equal(ms.requests.filter(({ url }) => url.endsWith('/sendMail')).length, cases.length); // never sent twice
});

test('answers an email above the quoted original', async (t) => {
  const { ms, run, file } = await setUp(t);
  const { id } = ms.addMessage('alice', { subject: 'Question', body: '<p>When?</p>', bodyType: 'html', to: [PEOPLE.alice, { name: 'Carol', address: 'carol@example.com' }] });
  const draft = await run('send_outlook_email', { replyToMessageId: id, body: 'Tomorrow <3\nAlice' });
  const saved = ms.boxes.alice.get(factsFrom(draft.text).draftId);
  assert.equal(saved.subject, 'RE: Question');
  assert.match(saved.body.content, /<body class="x"><div[^>]*>Tomorrow &lt;3<br>Alice<\/div><br><div>On that day someone wrote:<\/div><p>When\?<\/p>/);
  assert.match(draft.text, /To: bob@example\.com/);

  await run('send_outlook_email', { replyToMessageId: id, replyAll: true, body: 'All', attachments: [file('a.txt', 'A')], send_now: true });
  assert.deepEqual([addressesOf(ms.sent[0].toRecipients), addressesOf(ms.sent[0].ccRecipients)], [['bob@example.com'], ['carol@example.com']]);
  assert.equal(ms.sent[0].attachments[0].name, 'a.txt');
});

test('wrong or missing addresses stop everything', async (t) => {
  const { ms, run } = await setUp(t);
  for (const args of [{ to: 'bob' }, { to: 'bob@example.com, carol@' }, { send_now: true }, { to: '', send_now: true }, {}]) {
    const answer = await run('send_outlook_email', { subject: 'x', ...args });
    assert.equal(answer.isError, true, JSON.stringify(args));
    assert.match(answer.text, /Nothing was sent/);
  }
  assert.equal(ms.requests.length, 0);
  assert.deepEqual(toAddresses(' a@x.com ;b@y.org,\nA@X.com '), ['a@x.com', 'b@y.org']);
  assert.deepEqual(toAddresses(['Ann, Dr. <ann@x.com>', 'b@y.org, c@z.org']), ['ann@x.com', 'b@y.org', 'c@z.org']);
  assert.deepEqual(toAddresses('Ann <ann@x.com>, Bob <b@y.org>'), ['ann@x.com', 'b@y.org']);
  assert.deepEqual(toAddresses(undefined), []);
});

test('private files stay on the computer', async (t) => {
  const { ms, run, folder, file, documents } = await setUp(t);
  mkdirSync(join(folder, '.ssh'));
  mkdirSync(join(folder, 'data'));
  writeFileSync(join(folder, '.ssh', 'id_test'), 'key');
  writeFileSync(join(folder, 'data', 'msal-cache.json'), '{}');
  const cases = [
    [join(folder, '.ssh', 'id_test'), /hidden place/],
    [join(folder, 'data', 'msal-cache.json'), /cannot be sent/],
    [join(folder, 'nothing.txt'), /not found/],
    [documents, /not a file/],
    [file('empty.txt', ''), /empty/],
    ['bad\0name', /not found/],
  ];
  if (process.platform !== 'win32') {
    symlinkSync(join(folder, '.ssh', 'id_test'), join(documents, 'harmless.txt'));
    cases.push([join(documents, 'harmless.txt'), /hidden place/]);
  }
  for (const [path, expected] of cases) {
    const answer = await run('send_outlook_email', { to: 'bob@example.com', subject: 'x', attachments: [path], send_now: true });
    assert.equal(answer.isError, true, path);
    assert.match(answer.text, expected);
  }
  assert.equal(ms.requests.length, 0);
});

test('the settings can limit the folders and the size', async (t) => {
  const folder = temporaryFolder(t);
  mkdirSync(join(folder, 'Outgoing', '.hidden'), { recursive: true });
  mkdirSync(join(folder, 'Outgoing2'));
  for (const name of ['Outgoing/a.txt', 'Outgoing/.hidden/b.txt', 'Outgoing2/c.txt']) writeFileSync(join(folder, name), 'x');
  const rules = { sendFolders: [join(folder, 'Outgoing')], dataFolder: join(folder, 'data') };
  assert.equal(checkOutgoingFile(join(folder, 'Outgoing', 'a.txt'), rules).name, 'a.txt');
  // Hidden places stay closed inside a chosen folder, unless the hidden folder itself was chosen.
  assert.throws(() => checkOutgoingFile(join(folder, 'Outgoing', '.hidden', 'b.txt'), rules), { code: 'hidden_file' });
  const onPurpose = { ...rules, sendFolders: [join(folder, 'Outgoing'), join(folder, 'Outgoing', '.hidden')] };
  assert.equal(checkOutgoingFile(join(folder, 'Outgoing', '.hidden', 'b.txt'), onPurpose).name, 'b.txt');
  for (const path of [join(folder, 'Outgoing2', 'c.txt'), join(folder, 'Outgoing', '..', 'Outgoing2', 'c.txt')]) assert.throws(() => checkOutgoingFile(path, rules), { code: 'other_folder' });

  const { run, file, ms } = await setUp(t, { config: { maxSendBytes: 1 * MB } });
  const answer = await run('send_outlook_email', { to: 'bob@example.com', subject: 'x', attachments: [file('a.bin', bytes(0.6 * MB)), file('b.bin', bytes(0.6 * MB))] });
  assert.equal(answer.isError, true);
  assert.match(answer.text, /1\.2 MB together\. The limit is 1\.0 MB/);
  assert.equal(ms.requests.length, 0);
});

test('places where programs keep passwords and keys are closed', (t) => {
  const folder = temporaryFolder(t);
  const place = (path) => {
    const file = join(folder, ...path.split('/'));
    mkdirSync(dirname(file), { recursive: true });
    writeFileSync(file, 'x');
    return file;
  };
  const closed = [
    'Library/Keychains/login.keychain-db',
    'Library/Messages/chat.db',
    'Library/Application Support/Google/Chrome/Default/Login Data',
    'Library/Application Support/Firefox/Profiles/a/logins.json',
    'Library/Application Support/Claude/claude_desktop_config.json',
    'Library/Application Support/Claude/Claude Extensions Settings/a.json',
    'AppData/Local/Microsoft/Edge/User Data/Default/Login Data',
    'AppData/Roaming/Microsoft/Credentials/a',
    'AppData/Local/Packages/Mozilla.Firefox_x/LocalCache/Roaming/Mozilla/Firefox/Profiles/a/key4.db',
  ];
  const open = [
    'Library/Mobile Documents/com~apple~CloudDocs/report.pdf',
    'Library/CloudStorage/OneDrive-Example/report.pdf',
    'Library/Application Support/Claude/local-agent-mode-sessions/a/outputs/report.pdf',
    'AppData/Local/Temp/report.pdf',
    'Library/Application Support/Archive/report.pdf',
    'Documents/Google Chrome manual.pdf',
  ];
  for (const sendFolders of [[], [folder]]) {
    const rules = { sendFolders, dataFolder: join(folder, 'data') };
    for (const path of closed) assert.throws(() => checkOutgoingFile(place(path), rules), { code: 'hidden_file' }, path);
    for (const path of open) assert.ok(checkOutgoingFile(place(path), rules), path);
  }
  assert.deepEqual(['\\\\server\\share\\a.pdf', '//server/share/a.pdf', 'C:\\a.pdf'].map((path) => isOnServer(path, 'win32')), [true, true, false]);
  assert.equal(isOnServer('//Users/anna/a.pdf', 'darwin'), false);
});

test('paths are understood the way people write them', (t) => {
  const folder = temporaryFolder(t);
  writeFileSync(join(folder, 'my file.txt'), 'x');
  const rules = { sendFolders: [], dataFolder: join(folder, 'data') };
  for (const given of [join(folder, 'my file.txt'), `"${join(folder, 'my file.txt')}"`, `  ${join(folder, 'my file.txt')}\n`]) assert.equal(checkOutgoingFile(given, rules).name, 'my file.txt');
  assert.throws(() => checkOutgoingFile('~/there-is-no-such-file-here.txt', rules), (error) => error.message.includes(join(homedir(), 'there-is-no-such-file-here.txt')));
});

test('with reading only, there is no tool to send', async (t) => {
  const { client, run } = await setUp(t, { config: { readOnly: true } });
  const { tools } = await client.listTools();
  assert.equal(tools.some((tool) => tool.name === 'send_outlook_email'), false);
  assert.match((await run('health_check')).text, /Allowed: reading only/);
  assert.equal((await run('send_outlook_email', { to: 'bob@example.com', send_now: true }).catch(() => ({ isError: true }))).isError, true);
});
