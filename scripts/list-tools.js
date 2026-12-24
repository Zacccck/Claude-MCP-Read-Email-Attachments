import { Client, InMemoryTransport } from '@modelcontextprotocol/client';
import { createServer } from '../src/server.js';

/** The tools exactly as Claude gets them. */
export async function listTools(config = {}) {
  const nothing = () => {};
  const server = createServer({ config: { readOnly: false, maxSendBytes: 25 * 1024 * 1024, sendFolders: [], problems: [], ...config }, session: {}, log: nothing, read: nothing, originals: {}, version: '0.0.0' });
  const client = new Client({ name: 'list', version: '0.0.0' });
  const [here, there] = InMemoryTransport.createLinkedPair();
  await Promise.all([server.connect(there), client.connect(here)]);
  const { tools } = await client.listTools();
  await client.close();
  return tools;
}
