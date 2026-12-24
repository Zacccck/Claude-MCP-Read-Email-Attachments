import { appendFileSync, writeFileSync } from 'node:fs';
import { createFakeMicrosoft } from './fake-microsoft.js';
import { fillSampleMailbox } from './sample-mailbox.js';

// Loaded with `node --import` before the program itself. It puts the fake Microsoft in the
// place of the internet, so the program can be tested as it is, without a switch for tests.

const ms = createFakeMicrosoft();
await fillSampleMailbox(ms);
ms.state.knowsOldTokens = true;

const stuck = process.env.FAKE_STUCK_UPLOAD;
if (stuck) {
  // A large file never arrives. When the program ends, the drafts that are left are counted.
  const never = (request, signal) => new Promise((resolve, reject) => signal.addEventListener('abort', () => reject(signal.reason)));
  ms.state.replies.push({ match: (request, url) => url.host === 'outlook.office.com' && !writeFileSync(stuck, 'on its way'), reply: never });
  process.on('exit', () => writeFileSync(stuck, `${[...ms.boxes.alice.values()].filter((message) => message.isDraft).length} drafts`));
}

globalThis.fetch = async (input, init) => {
  const before = ms.sent.length;
  const response = await ms.fetch(input, init);
  for (const email of ms.sent.slice(before)) {
    const files = email.attachments.map(({ name, bytes }) => ({ name, size: bytes.length }));
    if (process.env.FAKE_SENT_FILE) appendFileSync(process.env.FAKE_SENT_FILE, JSON.stringify({ subject: email.subject, to: email.toRecipients, files }) + '\n');
  }
  return response;
};
