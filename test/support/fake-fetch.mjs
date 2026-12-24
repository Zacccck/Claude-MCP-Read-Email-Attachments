import { appendFileSync } from 'node:fs';
import { createFakeMicrosoft } from './fake-microsoft.js';
import { fillSampleMailbox } from './sample-mailbox.js';

// Loaded with `node --import` before the program itself. It puts the fake Microsoft in the
// place of the internet, so the program can be tested as it is, without a switch for tests.

const ms = createFakeMicrosoft();
await fillSampleMailbox(ms);
ms.state.knowsOldTokens = true;

globalThis.fetch = async (input, init) => {
  const before = ms.sent.length;
  const response = await ms.fetch(input, init);
  for (const email of ms.sent.slice(before)) {
    const files = email.attachments.map(({ name, bytes }) => ({ name, size: bytes.length }));
    if (process.env.FAKE_SENT_FILE) appendFileSync(process.env.FAKE_SENT_FILE, JSON.stringify({ subject: email.subject, to: email.toRecipients, files }) + '\n');
  }
  return response;
};
