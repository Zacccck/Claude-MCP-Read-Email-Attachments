import { strToU8, zipSync } from 'fflate';
import { PEOPLE } from './fake-microsoft.js';
import { buildMsg } from './ole-build.js';
import { buildDocx, buildSheet } from './office-build.js';
import { scannedPdf, tablePdf } from './pdf-fixtures.js';

// A small invented mailbox for the tests that start the whole program.

export async function fillSampleMailbox(ms) {
  const table = Buffer.from(tablePdf());
  const archive = Buffer.from(
    zipSync({
      'Offer/prices.csv': strToU8('Item,Price\nPaper towels,12.50\nHand soap,4.20\n'),
      'Offer/terms.txt': strToU8('Delivery within 10 days. Payment after 30 days.'),
      'Offer/invoice.pdf': new Uint8Array(table),
    })
  );
  ms.addMessage('alice', {
    subject: 'Offer for next quarter',
    body: '<p>Hi Alice,</p><p>the prices are in the ZIP file.</p><p>Bob</p>',
    bodyType: 'html',
    received: '2026-12-10T12:30:00Z',
    attachments: [
      { name: 'offer.zip', contentType: 'application/zip', bytes: archive },
      { name: 'scan.pdf', contentType: 'application/pdf', bytes: Buffer.from(await scannedPdf()) },
      { name: 'letter.docx', bytes: Buffer.from(await buildDocx()) },
      { name: 'book.xls', bytes: Buffer.from(await buildSheet('biff8')) },
      { name: 'old message.msg', bytes: Buffer.from(await buildMsg({ subject: 'Old', body: 'Text of the message', attachments: [] })) },
    ],
  });
  ms.addMessage('alice', { subject: 'No file', body: 'Lunch?', received: '2026-12-11T12:00:00Z' });
  ms.addMessage('bob', { subject: 'Private note of Bob', body: 'BOB-ONLY', from: PEOPLE.alice, received: '2026-12-12T12:00:00Z' });
}
