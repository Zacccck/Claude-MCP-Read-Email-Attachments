import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Client, InMemoryTransport } from '@modelcontextprotocol/client';
import { createOriginals } from '../../src/files/originals.js';
import { createLog } from '../../src/log.js';
import { createServer } from '../../src/server.js';
import { createFakeMicrosoft } from './fake-microsoft.js';
import { temporaryFolder } from './folders.js';

/** Reads nothing: it only shows what it was given. The real readers have their own tests. */
export const echoReader = async ({ bytes, filename, options }) => ({
  kind: 'text',
  text: `${filename}|${options.path ?? ''}|${options.view ?? ''}|${Buffer.from(bytes).toString('utf8')}`,
  images: options.view === 'page_images' ? [{ data: Buffer.from('picture'), mimeType: 'image/png', label: 'Page 1' }] : [],
  notes: [],
  faults: [],
});

/** Claude in front of the tools, and a fake Microsoft behind them. Alice is signed in. */
export async function connectClaude(t, { read = echoReader, config = {}, session = {}, version = '1.2.3' } = {}) {
  const folder = temporaryFolder(t);
  const ms = createFakeMicrosoft();
  let token = await ms.issue('alice');
  const signedIn = {
    renewals: 0,
    async getToken({ renew } = {}) {
      if (renew) {
        this.renewals += 1;
        token = await ms.issue('alice');
      }
      return { token, account: 'alice@example.com' };
    },
    hasAppId: () => true,
    status: async () => ({ state: 'signed_in', account: 'alice@example.com', method: 'browser' }),
    begin: async () => {},
    wait: async () => {},
    signOut: async () => {},
    ...session,
  };
  signedIn.getToken = signedIn.getToken.bind(signedIn);
  const settings = { readOnly: false, maxSendBytes: 25 * 1024 * 1024, sendFolders: [], dataFolder: join(folder, 'data'), problems: [], ...config };
  const log = createLog({ folder });
  const server = createServer({ config: settings, session: signedIn, log, read, originals: createOriginals({ folder: join(folder, 'originals') }), version, fetchImpl: ms.fetch });
  const client = new Client({ name: 'test', version: '1' });
  const [here, there] = InMemoryTransport.createLinkedPair();
  await Promise.all([server.connect(there), client.connect(here)]);
  t.after(() => client.close());

  return {
    ms,
    client,
    folder,
    session: signedIn,
    /** Calls a tool and returns its answer; `text` holds all text parts. */
    async run(name, args = {}, options) {
      const result = await client.callTool({ name, arguments: args }, options);
      return { ...result, text: result.content.filter((part) => part.type === 'text').map((part) => part.text).join('\n') };
    },
    logText: () => readFileSync(join(folder, 'log.txt'), 'utf8'),
  };
}

export const idFrom = (text, label) => new RegExp(`${label}: (\\S+)`).exec(text)[1];
export const factsFrom = (text) => JSON.parse(text.split('\n').at(-1));
