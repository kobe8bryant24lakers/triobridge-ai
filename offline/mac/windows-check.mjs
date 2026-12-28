import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as pause } from 'node:timers/promises';
import { promisify } from 'node:util';
import { gunzipSync } from 'node:zlib';
import { inPage } from '../page-steps.mjs';
import { buildWindowCheck, openWindow } from './window-driver.mjs';

const execute = promisify(execFile);
async function until(look, what, seconds = 60) {
  for (let left = seconds * 5; left; left--) {
    if (await look()) return true;
    await pause(200);
  }
  throw Error('Waited for ' + what);
}

/** The Mac windows of offline/verify-ui.mjs. */
export async function packagedWindows({ unpacked, work, home }) {
  const app = join(unpacked, 'TrioBridge AI.app');
  const node = join(app, 'Contents/Helpers/node');
  const program = await buildWindowCheck(join(work, 'window-check'));
  const workers = async () =>
    (await execute('/bin/ps', ['-axww', '-o', 'command='])).stdout
      .split('\n')
      .filter((line) => line.startsWith(node)).length;
  const open = async (host, HOME = home) => {
    // It has nothing to look for on the network.
    const updates = join(HOME, 'Library/Application Support/TrioBridge AI/updates');
    await mkdir(updates, { recursive: true });
    await writeFile(join(updates, 'updates.json'), '{"daily":false}');
    const before = await workers();
    const window = await openWindow(program, app, host, { ...process.env, HOME });
    return {
      ...window,
      close: async () =>
        (await window.close()) === 0 &&
        until(async () => (await workers()) === before, 'the worker to end', 10),
    };
  };
  return {
    address: 'triobridge://app/offline.html',
    open,
    async extra(host, window, run) {
      if (host === 'word') await files(window, run, join(home, 'files'));
      if (host === 'excel') await typing(window, run);
      if (host === 'powerpoint') await savedWork(open, join(home, 'before'));
    },
    // The system makes these for every program with a web view, in the account's own Library.
    async close() {
      for (const folder of ['WebKit', 'Caches'])
        await rm(join(homedir(), 'Library', folder, 'window-check'), {
          recursive: true,
          force: true,
        });
    },
    async verifyProgram() {
      // The shipped program itself, for the account it runs in: only on a machine that is thrown
      // away afterwards.
      if (process.env.RUNNER_ENVIRONMENT !== 'github-hosted') return;
      const executable = join(app, 'Contents/MacOS/TrioBridge AI');
      const first = spawn(executable, ['--office=powerpoint'], { stdio: 'inherit' });
      const count = async () =>
        Number((await execute(program, ['--windows', String(first.pid)])).stdout);
      try {
        await until(async () => (await count()) === 1, 'the shipped window');
        // An entry used while the workspace is open: the second start ends, and the window for
        // that app opens in this one.
        await execute(executable, ['--office=excel'], { timeout: 15000 });
        await until(async () => (await count()) === 2, 'a second window in the first program');
        await execute(executable, ['--office=excel'], { timeout: 15000 });
        await pause(1500);
        assert.equal(await count(), 2, 'A window that is open is used again.');
        assert.equal(await workers(), 2);
        await mkdir(join(work, 'pictures'), { recursive: true });
        await execute('/usr/sbin/screencapture', ['-x', join(work, 'pictures/shipped.png')]).catch(
          () => {},
        );
      } finally {
        const ended = once(first, 'exit');
        first.kill();
        await ended;
      }
      await until(async () => !(await workers()), 'the workers to end with the program', 10);
      console.log('The shipped program shows its windows, and a second start hands over to it.');
    },
  };
}

/** Downloads and file dialogs, which the page can't do by itself in this web view. */
async function files(window, run, folder) {
  await mkdir(join(folder, 'inner'), { recursive: true });
  const target = join(folder, '导出 1.txt');
  const [first, second] = ['a.csv', 'inner/b.csv'].map((name) => join(folder, name));
  for (const [path, text] of [
    [target, 'old'],
    [first, '1'],
    [second, '2'],
  ])
    await writeFile(path, text);
  const save = (text) =>
    run((_page, text) => {
      const link = document.createElement('a');
      link.href = URL.createObjectURL(new Blob([text]));
      link.download = 'triobridge 导出.txt';
      link.click();
    }, text);
  await window.choose(target);
  await save('new');
  await until(async () => (await readFile(target, 'utf8')) === 'new', 'the download', 10);
  assert.equal((await window.asked()).name, 'triobridge 导出.txt');
  await window.choose();
  await save('cancelled');
  await pause(500);
  assert.equal(await readFile(target, 'utf8'), 'new');
  assert.deepEqual(
    (await readdir(folder)).filter((name) => name.startsWith('.')),
    [],
  );
  const pick = (attributes) =>
    run(async (page, attributes) => {
      const input = Object.assign(document.createElement('input'), { type: 'file' });
      for (const [key, value] of Object.entries(attributes)) input.setAttribute(key, value);
      document.body.append(input);
      input.click();
      await page.until(() => input.files.length, 'files to be chosen');
      input.remove();
      return Promise.all(
        [...input.files].map(async (file) => [
          file.webkitRelativePath || file.name,
          await file.text(),
        ]),
      );
    }, attributes);
  await window.choose(first, second);
  assert.deepEqual(await pick({ accept: '.csv, .xlsx', multiple: '' }), [
    ['a.csv', '1'],
    ['b.csv', '2'],
  ]);
  assert.deepEqual((await window.asked()).types.sort(), ['csv', 'xlsx']);
  await window.choose(join(folder, 'inner'));
  assert.deepEqual(await pick({ webkitdirectory: '' }), [['inner/b.csv', '2']]);
  assert.equal((await window.asked()).folders, true);
  console.log('Downloads replace a file or leave it, and files and folders can be chosen.');
}

/** A Mac makes quotes curly and joins dashes in what people type, which breaks a formula. */
async function typing(window, run) {
  const typed = `=IF(A1="x", "it's" -- 5)`;
  await run(() => {
    const field = document.body.appendChild(document.createElement('textarea'));
    field.id = 'typed';
    field.style = 'position: fixed; inset: 50px; z-index: 99';
    field.focus();
  });
  await window.type(typed);
  await pause(500);
  const arrived = await run(() => {
    const field = document.getElementById('typed');
    field.remove();
    return field.value;
  });
  assert.equal(arrived, typed);
  console.log('What is typed arrives as it was typed.');
}

/** What the window up to v0.18.2 had saved is in the new one. */
async function savedWork(open, home) {
  const from = join(import.meta.dirname, '../../tests/fixtures/former-storage/tables');
  const to = join(home, 'Library/Application Support/TrioBridge AI/Local Storage/leveldb');
  await mkdir(to, { recursive: true });
  for (const name of await readdir(from))
    await writeFile(join(to, name.slice(0, -3)), gunzipSync(await readFile(join(from, name))));
  const window = await open('powerpoint', home);
  try {
    const [themes, heading] = await window.evaluate(
      inPage(async (page) => [
        localStorage.getItem('triobridge.presentation.saved-themes.v1'),
        (await page.see('heading', 'PowerPoint Workspace')).textContent,
      ]),
    );
    assert.equal(JSON.parse(themes)[0].name, '工作坊');
    assert.ok(heading);
  } finally {
    await window.close();
  }
  console.log('Deck themes and the language saved by the Electron window are kept.');
}
