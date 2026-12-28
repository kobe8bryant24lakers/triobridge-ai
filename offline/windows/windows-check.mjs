import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { createServer } from 'node:net';
import { join } from 'node:path';
import { setTimeout as pause } from 'node:timers/promises';
import { promisify } from 'node:util';
import { gunzipSync } from 'node:zlib';
import { chromium } from '@playwright/test';
import { inPage } from '../page-steps.mjs';

const execute = promisify(execFile);
async function until(look, what, seconds = 60) {
  for (let left = seconds * 5; left; left--) {
    const found = await look();
    if (found) return found;
    await pause(200);
  }
  throw Error('Waited for ' + what);
}
async function freePort() {
  const server = createServer().listen(0, '127.0.0.1');
  await once(server, 'listening');
  const { port } = server.address();
  await new Promise((done) => server.close(done));
  return port;
}

const address = 'https://triobridge.local/offline.html';
/** Opens `host`'s window of the program in `folder`, and drives it through WebView2's debugging port. */
export async function openWindow(folder, host, webView, environment = process.env) {
  const workers = async () => {
    const { stdout } = await execute('powershell.exe', [
      '-NoProfile',
      '-Command',
      `@(Get-Process node -ErrorAction SilentlyContinue | Where-Object Path -eq '${join(folder, 'node.exe')}').Count`,
    ]);
    return Number(stdout);
  };
  const port = await freePort();
  const env = {
    ...environment,
    WEBVIEW2_USER_DATA_FOLDER: webView,
    WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: '--remote-debugging-port=' + port,
  };
  const program = join(folder, 'TrioBridge AI.exe');
  const child = spawn(program, ['--office=' + host], { env, stdio: 'ignore' });
  let ended;
  const exit = once(child, 'exit').then(([code]) => (ended = code));
  const browser = await until(async () => {
    assert.equal(ended, undefined, 'The window ended with ' + ended);
    return chromium.connectOverCDP('http://127.0.0.1:' + port).catch(() => undefined);
  }, `${host}'s web view`);
  const pages = () =>
    browser
      .contexts()
      .flatMap((context) => context.pages())
      .filter((page) => page.url().split('#')[0] === address);
  const page = await until(() => pages()[0], `${host}'s page`);
  return {
    env,
    pages,
    evaluate: (script) => page.evaluate(script),
    picture: (path) => page.screenshot({ path, fullPage: true }),
    close: async () => {
      // As when the person closes them: Windows asks one window after the other to.
      let code = 'still running';
      for (let left = 20; left && code === 'still running'; left--) {
        await execute('taskkill.exe', ['/PID', String(child.pid)]).catch(() => {});
        code = await Promise.race([exit, pause(1000, 'still running')]);
      }
      await browser.close().catch(() => {});
      if (code === 'still running') child.kill();
      return code === 0 && until(async () => !(await workers()), 'the worker to end', 15);
    },
  };
}

/** The Windows windows of offline/verify-ui.mjs. */
export async function packagedWindows({ unpacked, work, home }) {
  const folder = join(unpacked, 'Workbench');
  const executable = join(folder, 'TrioBridge AI.exe');
  const open = async (host, place = home) => {
    const env = {
      ...process.env,
      LOCALAPPDATA: join(place, 'Local'),
      APPDATA: join(place, 'Roaming'),
    };
    // It has nothing to look for on the network.
    const updates = join(env.LOCALAPPDATA, 'TrioBridgeAI/updates');
    for (const data of [updates, env.APPDATA]) await mkdir(data, { recursive: true });
    await writeFile(join(updates, 'updates.json'), '{"daily":false}');
    return openWindow(folder, host, join(place, 'WebView'), env);
  };
  return {
    address,
    open,
    async extra(host, window) {
      if (host !== 'powerpoint') return;
      // The ribbon used while the workspace is open: the second start ends, and the window for
      // that app opens in the first.
      const start = () =>
        execute(executable, ['--office=excel'], { env: window.env, timeout: 20000 });
      await start();
      const excel = await until(() => window.pages()[1], 'a second window in the first program');
      await excel.evaluate(inPage((page) => page.see('heading', 'Excel 工作台').then(() => true)));
      const { inside, screen } = await excel.evaluate(
        inPage(async (page) => {
          const box = (await page.see('field', '输入要求')).getBoundingClientRect();
          return { inside: window.screenY + box.bottom, screen: window.screen.availHeight };
        }),
      );
      assert.ok(inside <= screen, `The request box ends at ${inside} of ${screen}.`);
      await start();
      await pause(1500);
      assert.equal(window.pages().length, 2, 'A window that is open is used again.');
      await mkdir(join(work, 'pictures'), { recursive: true });
      await excel.screenshot({ path: join(work, 'pictures/excel.png') });
      // The windows as Windows draws them, for people to look at.
      await execute('powershell.exe', [
        '-NoProfile',
        '-Command',
        `Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $screen = [Windows.Forms.Screen]::PrimaryScreen.Bounds
        $picture = New-Object Drawing.Bitmap $screen.Width, $screen.Height
        [Drawing.Graphics]::FromImage($picture).CopyFromScreen(0, 0, 0, 0, $picture.Size)
        $picture.Save('${join(work, 'pictures/screen.png')}')`,
      ]).catch(() => console.log('No picture of the screen here.'));
      console.log('A second start hands over to the first and ends.');
    },
    async verifyProgram() {
      await savedWork(open, join(home, 'before'));
    },
  };
}

/** What the window up to v0.18.2 had saved is in the new one, and stays there. */
async function savedWork(open, place) {
  const from = join(import.meta.dirname, '../../tests/fixtures/former-storage/tables');
  const to = join(place, 'Roaming/TrioBridge AI/Local Storage/leveldb');
  await mkdir(to, { recursive: true });
  for (const name of await readdir(from))
    await writeFile(join(to, name.slice(0, -3)), gunzipSync(await readFile(join(from, name))));
  for (const time of ['first', 'second']) {
    const window = await open('powerpoint', place);
    try {
      const themes = await window.evaluate(
        inPage(async (page) => {
          await page.see('heading', 'PowerPoint Workspace');
          return localStorage.getItem('triobridge.presentation.saved-themes.v1');
        }),
      );
      assert.equal(JSON.parse(themes)[0].name, '工作坊', `the ${time} start`);
    } finally {
      await window.close();
    }
  }
  console.log('Deck themes and the language saved by the Electron window are kept.');
}
