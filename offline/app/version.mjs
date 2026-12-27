import { readFileSync } from 'node:fs';

/** The version of the package that this worker came with. */
export const { version } = JSON.parse(readFileSync(new URL('package.json', import.meta.url)));
