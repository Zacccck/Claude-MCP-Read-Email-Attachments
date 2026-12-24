import { serveStdio } from '@modelcontextprotocol/server/stdio';
import { openLink } from './auth/browser.js';
import { createSession } from './auth/session.js';
import { createStore } from './auth/store.js';
import { createCalls } from './calls.js';
import { loadConfig } from './config.js';
import { createOriginals } from './files/originals.js';
import { createLog, errorCode } from './log.js';
import { createReader } from './read/index.js';
import { createServer } from './server.js';
import { readVersion } from './version.js';
import { fileURLToPath } from 'node:url';

/** Starts the extension. `rootUrl` is the folder that holds package.json. */
export function start(rootUrl) {
  const config = loadConfig({ programFolder: fileURLToPath(rootUrl) });
  const log = createLog({ folder: config.dataFolder });
  const session = createSession({ config, log, store: createStore(config.dataFolder), openLink });
  const originals = createOriginals();
  const calls = createCalls();
  const parts = { calls, config, log, session, originals, read: createReader(), version: readVersion(rootUrl) };

  // One mistake must not end the conversation: it is noted, and the next call works again.
  process.on('uncaughtException', (error) => {
    if (error?.code === 'EPIPE') process.exit(0); // Claude has closed the connection
    log('unexpected', { code: errorCode(error) });
  });
  process.on('unhandledRejection', (error) => log('unexpected', { code: errorCode(error) }));

  serveStdio(() => createServer(parts), { onerror: (error) => log('connection', { code: errorCode(error) }) });
  // Open pages of a sign-in would keep the program alive after Claude has gone.
  process.stdin.on('end', () => calls.end().then(() => process.exit(0)));
  log('started', { kind: parts.version });
  setTimeout(originals.cleanUp, 10_000).unref();
}
