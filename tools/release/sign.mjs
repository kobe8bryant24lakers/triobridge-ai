// usage: sign.mjs <folder with the four installers> <summary.json>
//        sign.mjs key
import { execFileSync } from 'node:child_process';
import { createHash, createPrivateKey, generateKeyPairSync, sign } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { readRelease, RELEASE_KEY } from '../../scripts/updates.mjs';

export const PACKAGES = ['Mac-arm64', 'Mac-x64', 'Windows-arm64', 'Windows-x64'].map(
  (target) => `TrioBridge-AI-${target}.zip`,
);

/** Writes update.json and update.json.sig beside the installers, if the app would accept them. */
export async function signRelease({ directory, version, summary, privateKey, key = RELEASE_KEY }) {
  const files = {};
  for (const name of PACKAGES) {
    const data = await readFile(join(directory, name));
    const sha256 = createHash('sha256').update(data).digest('hex');
    files[name] = { sha256, size: data.length };
  }
  const text =
    JSON.stringify({ product: 'triobridge-ai', version, summary, files }, null, 1) + '\n';
  const signature = sign(null, Buffer.from(text), privateKey).toString('base64') + '\n';
  readRelease(text, signature, key);
  await writeFile(join(directory, 'update.json'), text);
  await writeFile(join(directory, 'update.json.sig'), signature);
}

// The private half is in the login keychain of the Mac that releases are made on.
const ITEM = ['-a', 'triobridge-ai', '-s', 'TrioBridge release key'];
const quoted = (words) => words.map((word) => `"${word}"`).join(' ');

function createKey() {
  const { privateKey, publicKey } = generateKeyPairSync('ed25519');
  const secret = privateKey.export({ type: 'pkcs8', format: 'der' }).toString('base64');
  // Through its input: other programs can see what a command is started with. It refuses to
  // write over a key that is there.
  execFileSync('/usr/bin/security', ['-i'], {
    input: `add-generic-password ${quoted([...ITEM, '-w', secret])}\n`,
    stdio: ['pipe', 'inherit', 'inherit'],
  });
  if (!storedKey().equals(privateKey)) throw new Error('The keychain has another key already.');
  return publicKey.export({ type: 'spki', format: 'der' }).toString('base64');
}
function storedKey() {
  const secret = execFileSync('/usr/bin/security', ['find-generic-password', ...ITEM, '-w'], {
    encoding: 'utf8',
  });
  return createPrivateKey({
    key: Buffer.from(secret.trim(), 'base64'),
    type: 'pkcs8',
    format: 'der',
  });
}

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
  const [folder, summary] = process.argv.slice(2);
  if (folder === 'key') console.log(`RELEASE_KEY for scripts/updates.mjs:\n${createKey()}`);
  else {
    const { version } = JSON.parse(await readFile(new URL('../../package.json', import.meta.url)));
    await signRelease({
      directory: folder,
      version,
      summary: JSON.parse(await readFile(summary, 'utf8')),
      privateKey: storedKey(),
    });
    console.log(`Signed ${version}: update.json and update.json.sig`);
  }
}
