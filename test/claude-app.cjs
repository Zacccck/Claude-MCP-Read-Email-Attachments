// Runs the packed extension the way Claude Desktop does: with the Node.js inside Electron,
// in a "utility process". That one has no standard input, so the app passes the messages
// over a port and puts them into the place of standard input and output.
//
//   npx electron@45 test/claude-app.cjs "/tmp/Claude Extensions/server.mjs"

const { mkdtempSync, rmSync } = require('node:fs');
const { tmpdir } = require('node:os');
const { join, resolve } = require('node:path');
const { Readable } = require('node:stream');
const { pathToFileURL } = require('node:url');

if (process.parentPort) beTheExtension();
else beTheApp();

function beTheExtension() {
  process.parentPort.once('message', async ({ ports: [port] }) => {
    const input = new Readable({ read() {} });
    for (const name of [Symbol.asyncIterator, 'on', 'once', 'addListener', 'removeListener', 'removeAllListeners', 'setEncoding', 'read', 'pause', 'resume', 'isPaused', 'pipe', 'unpipe', 'destroy']) {
      process.stdin[name] = input[name].bind(input);
    }
    process.stdout.write = (chunk, encoding, done) => {
      port.postMessage(String(chunk));
      const callback = typeof encoding === 'function' ? encoding : done;
      if (callback) process.nextTick(callback);
      return true;
    };
    port.on('message', ({ data }) => input.push(data));
    port.start();
    // The invented Microsoft takes the place of the internet.
    await import(pathToFileURL(join(__dirname, 'support', 'fake-fetch.mjs')).href);
    await import(pathToFileURL(process.argv[2]).href);
  });
}

function beTheApp() {
  const { app, utilityProcess, MessageChannelMain } = require('electron');
  const program = resolve(process.argv.at(-1));
  const folder = mkdtempSync(join(tmpdir(), 'outlook-attachments-app-'));
  const giveUp = setTimeout(() => end('no end after two minutes'), 120_000);
  app.dock?.hide();

  function end(problem) {
    clearTimeout(giveUp);
    rmSync(folder, { recursive: true, force: true, maxRetries: 3 });
    console.log(problem ? `FAILED: ${problem}` : `Works inside Electron ${process.versions.electron} with Node.js ${process.versions.node}, ${process.platform}.`);
    app.exit(problem ? 1 : 0);
  }

  app.whenReady().then(async () => {
    const env = { PATH: process.env.PATH, SystemRoot: process.env.SystemRoot, HOME: folder, USERPROFILE: folder, LOCALAPPDATA: folder, TMPDIR: folder, TEMP: folder, TMP: folder, M365_CLIENT_ID: 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee', M365_AUTO_OPEN_BROWSER: 'false' };
    const child = utilityProcess.fork(__filename, [program], { stdio: 'pipe', env: Object.fromEntries(Object.entries(env).filter(([, value]) => value)) });
    child.stderr.on('data', (data) => console.log(`(extension) ${data}`));
    child.once('exit', (code) => end(`the extension has ended by itself (${code})`));
    const { port1, port2 } = new MessageChannelMain();
    const waiting = new Map();
    let rest = '';
    port1.on('message', ({ data }) => {
      const lines = (rest + data).split('\n');
      rest = lines.pop();
      for (const answer of lines.filter(Boolean).map((line) => JSON.parse(line))) waiting.get(answer.id)?.(answer);
    });
    port1.start();
    child.postMessage('start', [port2]);

    const say = (message) => port1.postMessage(`${JSON.stringify({ jsonrpc: '2.0', ...message })}\n`);
    const ask = (method, params) =>
      new Promise((done) => {
        const id = waiting.size + 1;
        waiting.set(id, done);
        say({ id, method, params });
      });
    async function run(name, args = {}) {
      const { result, error } = await ask('tools/call', { name, arguments: args });
      const text = (result?.content ?? []).map((part) => part.text ?? '').join('\n');
      if (error || result.isError) throw new Error(`${name}: ${error?.message ?? text}`);
      return text;
    }
    const expect = (text, wanted) => {
      if (!wanted.test(text)) throw new Error(`${wanted} is missing in:\n${text.slice(0, 1500)}`);
    };

    try {
      await ask('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'test', version: '1' } });
      say({ method: 'notifications/initialized' });
      if ((await ask('tools/list', {})).result.tools.length !== 10) throw new Error('there should be ten tools');
      await run('begin_auth', { method: 'code' });
      expect(await run('auth_status'), /Signed in: yes/);
      const messageId = /Message ID: (\S+)/.exec(await run('list_recent_messages'))[1];
      const files = [...(await run('list_email_attachments', { messageId })).matchAll(/^\d+\. (.+) - .+\n {3}Attachment ID: (\S+)$/gm)];
      const inside = { 'offer.zip': /Paper towels,12\.50/, 'scan.pdf': /Stapler\s+8\.25/, 'letter.docx': /Example Corp/, 'book.xls': /### Sheet: /, 'old message.msg': /Text of the message/ };
      if (files.length !== Object.keys(inside).length) throw new Error('attachments are missing');
      for (const [, name, attachmentId] of files) expect(await run('read_email_attachment', { messageId, attachmentId }), inside[name]);
      expect(await run('sign_out'), /Signed out/);
    } catch (error) {
      return end(error.message);
    }
    child.removeAllListeners('exit');
    child.once('exit', () => end());
    child.kill();
  });
}
