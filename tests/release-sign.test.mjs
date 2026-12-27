import { test } from 'node:test';
import assert from 'node:assert/strict';
import { generateKeyPairSync } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PACKAGES, signRelease } from '../tools/release/sign.mjs';
import { readRelease, RELEASE_KEY } from '../scripts/updates.mjs';

const pair = () => {
  const { publicKey, privateKey } = generateKeyPairSync('ed25519');
  return {
    privateKey,
    key: publicKey.export({ type: 'spki', format: 'der' }).toString('base64'),
  };
};
async function folder(t, files = PACKAGES) {
  const directory = await mkdtemp(join(tmpdir(), 'triobridge-release-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  for (const name of files) await writeFile(join(directory, name), `package ${name}`);
  return directory;
}
const summary = { en: 'Updates inside the app.', zh: '在应用里更新。' };

test('a signed release names every installer, and the app accepts it', async (t) => {
  const directory = await folder(t);
  const { privateKey, key } = pair();
  await signRelease({ directory, version: '0.21.0', summary, privateKey, key });
  const [text, signature] = await Promise.all(
    ['update.json', 'update.json.sig'].map((name) => readFile(join(directory, name), 'utf8')),
  );
  const release = readRelease(text, signature, key);
  assert.equal(release.version, '0.21.0');
  assert.deepEqual(release.summary, summary);
  assert.deepEqual(Object.keys(release.files).sort(), [...PACKAGES].sort());
  const { size, sha256 } = release.files['TrioBridge-AI-Mac-arm64.zip'];
  assert.equal(size, 'package TrioBridge-AI-Mac-arm64.zip'.length);
  assert.match(sha256, /^[a-f0-9]{64}$/);
});

test('nothing is signed that the installed apps would refuse', async (t) => {
  const { privateKey, key } = pair();
  const sign = (more) => signRelease({ version: '0.21.0', summary, privateKey, key, ...more });
  await assert.rejects(sign({ directory: await folder(t, PACKAGES.slice(1)) }), { code: 'ENOENT' });
  const directory = await folder(t);
  await assert.rejects(sign({ directory, key: pair().key }), { code: 'untrusted' });
  await assert.rejects(sign({ directory, summary: { en: 'x'.repeat(401), zh: '新' } }), {
    code: 'untrusted',
  });
  await assert.rejects(readFile(join(directory, 'update.json')), { code: 'ENOENT' });
});

test('the app has the public half of the key that releases are signed with', () => {
  // An Ed25519 key in DER: 44 bytes.
  assert.equal(Buffer.from(RELEASE_KEY, 'base64').length, 44);
});
