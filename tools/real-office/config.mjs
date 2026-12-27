import { randomBytes } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const ROOT = fileURLToPath(new URL('../..', import.meta.url));
export const WORK = join(ROOT, '.superpowers/tmp/real-office');
export const PORT = 3443;
export const TEST_ID = '6f3c1f6e-2f0b-4c0a-9a53-2f0f5b0f7c11';
export const APPS = { word: 'Word', excel: 'Excel', powerpoint: 'Powerpoint' };

/** The certificate that installing the pane made for localhost and this Mac trusts. */
export const CERTIFICATES =
  process.env.REAL_OFFICE_CERTIFICATES ??
  join(homedir(), 'Library/Application Support/TrioBridge AI/local-app/certificates');

/** The address is random and stays on this computer, so that no other page can guess it. */
export async function token() {
  const file = join(WORK, 'token');
  try {
    return (await readFile(file, 'utf8')).trim();
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
  await mkdir(WORK, { recursive: true, mode: 0o700 });
  const made = randomBytes(24).toString('hex');
  await writeFile(file, made + '\n', { mode: 0o600, flag: 'wx' });
  return made;
}
export const address = async () => `https://localhost:${PORT}/${await token()}`;
