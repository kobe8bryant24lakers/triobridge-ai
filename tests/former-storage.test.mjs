import assert from 'node:assert/strict';
import { test } from 'node:test';
import { runInNewContext } from 'node:vm';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gunzipSync } from 'node:zlib';
import { formerStorage, restoring } from '../offline/app/former-storage.mjs';

const fixtures = fileURLToPath(new URL('fixtures/former-storage/', import.meta.url));
const themes = 'triobridge.presentation.saved-themes.v1';
const template = 'triobridge.presentation.template-theme.v1';

// Both were written by a real Chromium from a file: page, as the window up to v0.18.2 did. The
// second holds enough for its LevelDB to have moved entries into compressed tables.
for (const kind of ['log', 'tables'])
  test(`what the Electron window saved is read back: ${kind}`, async (t) => {
    const directory = await mkdtemp(join(tmpdir(), 'triobridge-former-'));
    t.after(() => rm(directory, { recursive: true }));
    const files = await readdir(join(fixtures, kind));
    assert.equal(
      files.some((name) => name.endsWith('.ldb.gz')),
      kind === 'tables',
    );
    for (const name of files)
      await writeFile(
        join(directory, name.slice(0, -3)),
        gunzipSync(await readFile(join(fixtures, kind, name))),
      );
    const saved = await formerStorage(directory);
    assert.deepEqual(Object.keys(saved).sort(), [themes, template, 'triobridge.ui-language.v1']);
    // The latest value counts, in any script, and what was removed stays removed.
    assert.deepEqual(JSON.parse(saved[themes]), [{ name: '工作坊', accent: '#2447A8' }]);
    assert.equal(JSON.parse(saved[template]).theme.font, 'Arial');
    assert.equal(saved['triobridge.ui-language.v1'], 'en');
  });

test('a computer that never had the Electron window, or a damaged one, has nothing to bring', async () => {
  assert.deepEqual(await formerStorage(join(fixtures, 'missing')), {});
  assert.deepEqual(await formerStorage(join(fixtures, 'log')), {});
});

test('saved work is put back once, and never over what the new window has', () => {
  const store = new Map([['kept', 'new']]);
  const window = {};
  window.top = window;
  const localStorage = {
    getItem: (key) => store.get(key) ?? null,
    setItem: (key, value) => store.set(key, value),
  };
  const run = (saved) => runInNewContext(restoring(saved), { window, localStorage });
  run({ kept: 'old', theme: '{"name":"\u2028 \'工作坊\'"}' });
  assert.equal(store.get('kept'), 'new');
  assert.equal(JSON.parse(store.get('theme')).name, "\u2028 '工作坊'");
  // Removed by the person since: it stays removed.
  store.delete('theme');
  run({ theme: 'again' });
  assert.equal(store.has('theme'), false);
});
