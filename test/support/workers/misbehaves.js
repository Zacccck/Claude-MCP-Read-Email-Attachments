import { parentPort, workerData } from 'node:worker_threads';

// A reader that does what a bad file could make a real one do.
const { filename } = workerData;
if (filename === 'forever') for (;;);
if (filename === 'memory') {
  const all = [];
  for (;;) all.push(new Array(1_000_000).fill(filename));
}
if (filename === 'exit') process.exit(3);
if (filename === 'throws') throw new Error('Salary 90000');
if (filename === 'prints') {
  console.log('{"jsonrpc":"2.0"} printed by a library');
  console.error('printed by a library');
}
parentPort.postMessage({ ok: true, kind: 'text', text: `${filename} ${Object.keys(process.env).length}`, notes: [], images: [], faults: [] });
