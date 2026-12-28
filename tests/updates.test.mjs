import { afterEach, beforeEach, test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import {
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  rename,
  rm,
  stat,
  utimes,
  writeFile,
} from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createUpdateActions, createUpdates, isNewer, readRelease } from '../scripts/updates.mjs';

const { publicKey, privateKey } = generateKeyPairSync('ed25519');
const key = publicKey.export({ type: 'spki', format: 'der' }).toString('base64');
const TARGET = 'Mac-arm64';
const FILE = `TrioBridge-AI-${TARGET}.zip`;
const sha256 = (data) => createHash('sha256').update(data).digest('hex');
const DAY = 24 * 60 * 60 * 1000;

const PACKAGE = Buffer.from('a new version '.repeat(4000));
const release = (more = {}) => ({
  product: 'triobridge-ai',
  version: '0.21.0',
  files: { [FILE]: { sha256: sha256(PACKAGE), size: PACKAGE.length } },
  summary: { en: 'Updates inside the app.', zh: '在应用里更新。' },
  ...more,
});
const signed = (value, by = privateKey) => {
  const text = JSON.stringify(value);
  return { text, signature: sign(null, Buffer.from(text), by).toString('base64') };
};

let directory, server, files, asked;
beforeEach(async () => {
  directory = await mkdtemp(join(tmpdir(), 'triobridge-updates-'));
  asked = [];
  files = {};
  server = createServer((req, res) => {
    const name = req.url.split('/').pop();
    asked.push(name);
    const answer = files[name];
    if (answer === undefined) return res.writeHead(404).end();
    if (typeof answer === 'function') return answer(res);
    res.writeHead(200, { 'Content-Length': Buffer.byteLength(answer) }).end(answer);
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  publish(release());
});
afterEach(async () => {
  server.closeAllConnections();
  await new Promise((resolve) => server.close(resolve));
  await rm(directory, { recursive: true, force: true });
});
function publish(value, by) {
  const { text, signature } = signed(value, by);
  files['update.json'] = text;
  files['update.json.sig'] = signature;
  files[FILE] = PACKAGE;
}
function updates(more = {}) {
  const applied = [];
  const made = createUpdates({
    version: '0.20.0',
    target: TARGET,
    directory,
    key,
    base: `http://127.0.0.1:${server.address().port}/releases`,
    apply: async (file, version) => {
      applied.push([file, version, sha256(await readFile(file)), (await stat(file)).mode & 0o077]);
      await made.applying?.();
    },
    ...more,
  });
  return Object.assign(made, { applied });
}

test('only a higher version is newer', () => {
  for (const [a, b] of [
    ['0.21.0', '0.20.9'],
    ['1.0.0', '0.99.99'],
    ['0.20.10', '0.20.9'],
  ]) {
    assert.ok(isNewer(a, b));
    assert.ok(!isNewer(b, a));
  }
  assert.ok(!isNewer('0.20.0', '0.20.0'));
  for (const odd of ['', '1.2', 'v1.2.3', '1.2.3-beta', '1.2.x', undefined])
    assert.ok(!isNewer(odd, '0.0.1'));
});

test('a release is read only when it was signed with the key of the releases', () => {
  const { text, signature } = signed(release());
  assert.equal(readRelease(text, signature, key).version, '0.21.0');
  const other = generateKeyPairSync('ed25519').privateKey;
  for (const [what, its] of [
    [text.replace('0.21.0', '0.22.0'), signature],
    [text, signed(release(), other).signature],
    [text, ''],
    [text, 'not a signature'],
  ])
    assert.throws(() => readRelease(what, its, key), { message: /signature/ });
  // Signed, but not a release of this product.
  for (const odd of [
    release({ product: 'something else' }),
    release({ version: 'latest' }),
    release({ files: { [FILE]: { sha256: 'short', size: 5 } } }),
    release({ files: { '../evil.zip': { sha256: sha256('x'), size: 1 } } }),
    [],
  ]) {
    const made = signed(odd);
    assert.throws(() => readRelease(made.text, made.signature, key), { message: /release/ });
  }
});

test('says that there is a newer version, and looks once a day', async () => {
  let now = Date.parse('2026-12-27T09:00:00Z');
  const app = updates({ now: () => now });
  assert.deepEqual(await app.state(), {
    version: '0.20.0',
    latest: '0.21.0',
    available: true,
    summary: { en: 'Updates inside the app.', zh: '在应用里更新。' },
    checkedAt: now,
    daily: true,
  });
  assert.deepEqual(asked, ['update.json', 'update.json.sig']);
  now += DAY / 2;
  assert.equal((await app.state()).available, true);
  // Another window, or the next start, doesn't look again either.
  assert.equal((await updates({ now: () => now }).state()).latest, '0.21.0');
  assert.equal(asked.length, 2);
  now += DAY;
  await app.state();
  assert.equal(asked.length, 4);
  await app.check();
  assert.equal(asked.length, 6);
});

test('an app that is up to date, or newer, has nothing to offer', async () => {
  for (const version of ['0.21.0', '0.22.0']) {
    const { available, latest, summary } = await updates({ version }).state();
    assert.deepEqual([available, latest], [false, '0.21.0']);
    // The version that was just installed can still say what is new in it.
    assert.equal(summary?.en, version === '0.21.0' ? 'Updates inside the app.' : undefined);
  }
  // Nor when the release has nothing for this computer.
  publish(
    release({ files: { 'TrioBridge-AI-Windows-x64.zip': { sha256: sha256('x'), size: 1 } } }),
  );
  assert.equal((await updates().check()).available, false);
});

test('can be told not to look, and still looks when asked', async () => {
  const app = updates();
  assert.equal((await app.setDaily(false)).daily, false);
  assert.deepEqual(asked, []);
  assert.equal((await updates().state()).available, false);
  assert.deepEqual(asked, []);
  assert.equal((await app.check()).available, true);
  assert.equal((await app.setDaily(true)).daily, true);
});

test('stays quiet without a connection, and says why when asked', async () => {
  delete files['update.json'];
  const app = updates();
  const state = await app.state();
  assert.deepEqual([state.available, state.error], [false, undefined]);
  await assert.rejects(app.check(), { code: 'unreachable' });
  files['update.json'] = signed(release()).text.replace('0.21.0', '9.9.9');
  await assert.rejects(app.check(), { code: 'untrusted' });
  assert.equal((await app.state()).available, false);
});

// A window looks when it opens, and someone may ask at that moment, or in a second window. Windows
// doesn't let two of them put the note in place at once.
test('looks once for all who ask at the same time', async () => {
  const app = updates();
  const [state, first, second] = await Promise.all([app.state(), app.check(), app.check()]);
  for (const one of [state, first, second]) assert.equal(one.available, true);
  assert.deepEqual(asked.sort(), ['update.json', 'update.json.sig']);
});

test('finds the newer version even when what it found can’t be noted at once, or at all', async () => {
  const refused = (code) => Object.assign(new Error(code), { code });
  let tries = 0;
  const app = updates({
    replace: async (from, to) => {
      if (++tries < 4) throw refused(['EPERM', 'EACCES', 'EBUSY'][tries - 1]);
      await rename(from, to);
    },
  });
  assert.equal((await app.check()).available, true);
  assert.equal(tries, 4);
  assert.equal((await updates({ now: () => Date.now() + 1000 }).state()).available, true);
  assert.equal(asked.length, 2, 'It was noted, so nobody has to look again.');
  const never = updates({ replace: async () => Promise.reject(refused('EROFS')) });
  assert.equal((await never.check()).available, true);
  assert.deepEqual(await readdir(directory), ['updates.json'], 'No half-written note stays.');
});

test('keeps being told not to look, while it is looking', async () => {
  let answer;
  const text = files['update.json'];
  files['update.json'] = (res) => (answer = () => res.end(text));
  const app = updates();
  const looking = app.check();
  while (!answer) await new Promise((resolve) => setTimeout(resolve, 5));
  await app.setDaily(false);
  answer();
  assert.equal((await looking).daily, false);
  assert.equal((await app.state()).daily, false);
});

test('downloads the package, checks it and hands it to its own installer', async () => {
  const app = updates();
  await app.state();
  let installer;
  const opened = new Promise((resolve) => (installer = resolve));
  app.applying = async () => {
    // Whoever asks meanwhile hears how far it is.
    installer((await app.state()).installing);
  };
  const steps = [];
  await app.install((step) => steps.push(step));
  assert.deepEqual(await opened, {
    step: 'installing',
    done: PACKAGE.length,
    size: PACKAGE.length,
  });
  assert.equal(app.applied.length, 1);
  const [file, version, hash, others] = app.applied[0];
  assert.deepEqual([version, hash, others], ['0.21.0', sha256(PACKAGE), 0]);
  assert.ok(file.startsWith(directory));
  // The installer has unpacked it by then.
  await assert.rejects(stat(file), { code: 'ENOENT' });
  assert.deepEqual(steps.at(-1), {
    step: 'installing',
    done: PACKAGE.length,
    size: PACKAGE.length,
  });
  assert.ok(steps.some(({ step }) => step === 'downloading'));
});

test('never installs a package that isn’t the one that was signed', async () => {
  for (const [what, code] of [
    [Buffer.from(PACKAGE).fill('x', 5, 6), 'damaged'],
    [Buffer.concat([PACKAGE, Buffer.from('more')]), 'damaged'],
    [PACKAGE.subarray(0, 100), 'damaged'],
    [undefined, 'unreachable'],
  ]) {
    publish(release());
    files[FILE] = what;
    const app = updates();
    await assert.rejects(app.install(), { code });
    assert.deepEqual(app.applied, []);
    // Nothing is left of it.
    assert.deepEqual(
      (await readdir(directory)).filter((name) => name.includes('.zip')),
      [],
    );
  }
});

test('stops a download that is far larger than it should be, or that breaks off', async () => {
  files[FILE] = (res) => {
    res.writeHead(200);
    const more = () => res.destroyed || res.write(Buffer.alloc(65536), () => setImmediate(more));
    more();
    res.on('error', () => {});
  };
  await assert.rejects(updates().install(), { code: 'damaged' });
  files[FILE] = (res) => {
    res.writeHead(200, { 'Content-Length': PACKAGE.length });
    res.write(PACKAGE.subarray(0, 1000), () => res.destroy());
  };
  await assert.rejects(updates().install(), { code: 'unreachable' });
});

test('installs once, however often it is asked', async () => {
  const app = updates();
  const both = await Promise.allSettled([app.install(), app.install()]);
  assert.deepEqual(both.map(({ status }) => status).sort(), ['fulfilled', 'rejected']);
  assert.equal(both.find(({ status }) => status === 'rejected').reason.code, 'busy');
  assert.equal(app.applied.length, 1);
});

test('starts afresh when what it had noted can’t be read', async () => {
  await writeFile(join(directory, 'updates.json'), '{broken');
  assert.equal((await updates().state()).available, true);
  // A note can't make it offer what wasn't signed: it looks again.
  await writeFile(
    join(directory, 'updates.json'),
    JSON.stringify({
      checkedAt: Date.now(),
      text: '{"version":"9.9.9"}',
      signature: 'x',
      daily: true,
    }),
  );
  assert.equal((await updates().state()).latest, '0.21.0');
});

test('an installer that waits for Office to be closed is said, and not started twice', async () => {
  let waits = true;
  const app = updates({ waiting: async () => waits });
  assert.equal((await app.check()).waiting, true);
  await assert.rejects(app.install(), { code: 'busy' });
  assert.deepEqual(app.applied, []);
  waits = false;
  const { waiting, error } = await app.state();
  assert.deepEqual([waiting, error], [undefined, undefined]);
  await app.install();
  assert.equal(app.applied.length, 1);
});

test('removes what earlier updates left behind, but nothing that may still be in use', async () => {
  const [old, recent] = [
    'aaaaaaaa-0000-4000-8000-000000000001',
    'aaaaaaaa-0000-4000-8000-000000000002',
  ];
  const hourAgo = new Date(Date.now() - 60 * 60 * 1000);
  for (const name of [old, recent, 'something else']) {
    await mkdir(join(directory, name, 'bundle'), { recursive: true });
    await writeFile(join(directory, `${name}.zip`), 'x');
    if (name === recent) continue;
    for (const path of [name, `${name}.zip`]) await utimes(join(directory, path), hourAgo, hourAgo);
  }
  let waits = true;
  const app = updates({ waiting: async () => waits });
  await app.check();
  assert.equal((await readdir(directory)).length, 7);
  waits = false;
  await app.check();
  assert.deepEqual((await readdir(directory)).sort(), [
    recent,
    `${recent}.zip`,
    'something else',
    'something else.zip',
    'updates.json',
  ]);
});

/** Asks until `done` says that this is the state it waits for. */
async function until(act, done) {
  for (;;) {
    const state = await act('state');
    if (done(state)) return state;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
}

test('every action answers with the state, and an error is a code in it', async () => {
  const app = updates();
  const act = createUpdateActions(app);
  assert.equal((await act('state', {})).available, true);
  assert.equal((await act('daily', { daily: false })).daily, false);
  delete files['update.json'];
  const failed = await act('check', {});
  assert.deepEqual(
    [failed.error, failed.available, failed.version],
    ['unreachable', true, '0.20.0'],
  );
  // It was about that one look.
  assert.equal((await act('state', {})).error, undefined);
  for (const [action, data] of [
    ['apply', {}],
    ['constructor', {}],
    ['state', { url: 'https://example.com' }],
    ['install', { version: '0.0.1' }],
    ['daily', {}],
    ['daily', { daily: 'no' }],
    ['state', []],
  ])
    await assert.rejects(act(action, data), { message: '未知的更新请求。' });
});

test('an update goes on in the background, and what went wrong stays to be read', async () => {
  let fail = true;
  const app = updates({
    apply: async () => {
      if (fail) throw new Error('the disk is full');
    },
  });
  const act = createUpdateActions(app);
  await act('check', {});
  let download;
  files[FILE] = (res) => (download = () => res.writeHead(200).end(PACKAGE));
  const started = await act('install', {});
  assert.equal(started.installing.step, 'downloading');
  // Asked again, by another window for example, it doesn't start over.
  await act('install', {});
  await until(act, () => download);
  download();
  const ended = await until(act, (state) => !state.installing);
  assert.equal(ended.error, 'failed');
  assert.equal((await act('state', {})).error, 'failed');
  assert.equal(asked.filter((name) => name === FILE).length, 1);
  fail = false;
  files[FILE] = PACKAGE;
  assert.equal((await act('install', {})).error, undefined);
  assert.equal((await until(act, (state) => !state.installing)).error, undefined);
});
