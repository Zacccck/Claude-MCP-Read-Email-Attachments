import { readFileSync } from 'node:fs';

/** The version stands in one place only: package.json. */
export const readVersion = (rootUrl) => JSON.parse(readFileSync(new URL('package.json', rootUrl), 'utf8')).version;
