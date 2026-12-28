import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import { once } from 'node:events';
import { mkdir, readFile, readdir, rm, stat, writeFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { request } from 'node:https';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
import { setTimeout as pause } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';
import { promisify } from 'node:util';

// Installs the package that was just built, makes that copy an older version whose releases are
// on this computer, and lets it update itself with the same package. From a click on Update to
// the new version being open, all of it is the shipped code.
assert.equal(
  process.env.RUNNER_ENVIRONMENT,
  'github-hosted',
  'Use an ephemeral hosted runner: this installs and removes TrioBridge for the account.',
);
const execute = promisify(execFile);
const mac = process.platform === 'darwin';
const { arch } = process;
const OLD = '0.0.1';
const { version } = JSON.parse(await readFile('package.json', 'utf8'));
const work = resolve('build', `native-${process.platform}-${arch}`);
const name = `TrioBridge-AI-${mac ? 'Mac' : 'Windows'}-${arch}.zip`;
const archive = await readFile(join('dist-install', name));

async function until(look, what, seconds = 60) {
  for (const end = Date.now() + seconds * 1000; ;) {
    const found = await look();
    if (found) return found;
    if (Date.now() > end) throw Error('Waited for ' + what);
    await pause(250);
  }
}
const gone = (path) =>
  stat(path).then(
    () => false,
    () => true,
  );

// The releases: signed with a key of this check, and downloaded over plain HTTP.
const { publicKey, privateKey } = generateKeyPairSync('ed25519');
const release = JSON.stringify({
  product: 'triobridge-ai',
  version,
  summary: { en: 'The package that was just built.', zh: '刚刚构建的安装包。' },
  files: {
    [name]: { size: archive.length, sha256: createHash('sha256').update(archive).digest('hex') },
  },
});
const files = {
  'update.json': release,
  'update.json.sig': sign(null, Buffer.from(release), privateKey).toString('base64'),
  [name]: archive,
};
const server = createServer((req, res) => {
  const file = files[req.url.split('/').pop()];
  res.writeHead(file ? 200 : 404).end(file);
});
server.listen(0, '127.0.0.1');
await once(server, 'listening');

/** Makes the copy in `app` an older one that finds its releases here. */
async function age(app, folder) {
  const modules = join(app, folder, 'updates.mjs');
  const source = await readFile(modules, 'utf8');
  const key = publicKey.export({ type: 'spki', format: 'der' }).toString('base64');
  const aged = source
    .replace(/(export const RELEASES =\s*')[^']+/, `$1http://127.0.0.1:${server.address().port}`)
    .replace(/(export const RELEASE_KEY =\s*')[^']+/, `$1${key}`);
  assert.ok(aged.includes(key) && aged.includes('http://127.0.0.1'), 'The constants moved.');
  await writeFile(modules, aged);
  const info = join(app, 'package.json');
  await writeFile(info, (await readFile(info, 'utf8')).replace(`"${version}"`, `"${OLD}"`));
  assert.equal(await versionOf(app), OLD);
}
const versionOf = async (app) =>
  JSON.parse(await readFile(join(app, 'package.json'), 'utf8').catch(() => '{}')).version;

async function onMac() {
  const { getOrCreateLocalCapability } = await import('../scripts/local-capability.mjs');
  const { installedRoot } = await import('../scripts/local-install-files.mjs');
  const { sharedModelsDirectory } = await import('../scripts/shared-model-store.mjs');
  const { buildWindowCheck } = await import('./mac/window-driver.mjs');
  const local = installedRoot();
  const folder = join(work, 'update-check');
  await mkdir(folder, { recursive: true });
  await execute('/usr/bin/ditto', ['-x', '-k', join('dist-install', name), folder]);
  const command = async (file) => {
    const { stdout } = await execute('/bin/bash', [join(folder, 'bundle', file)], { cwd: '/' });
    return stdout;
  };
  // Trusting the pane's certificate asks the person, and nobody is here to answer. The packaged
  // installer runs without that one step. An update has nothing to ask.
  const unpacked = join(folder, 'unpacked');
  await mkdir(unpacked);
  await execute('/usr/bin/tar', ['-xJf', join(folder, 'bundle/TrioBridge.tar.xz'), '-C', unpacked]);
  const scripts = join(unpacked, 'Embedded-Taskpane/app/scripts');
  const enablePane = () =>
    execute(
      join(unpacked, 'Embedded-Taskpane/runtime/node'),
      [
        '--input-type=module',
        '-e',
        `const { runInstaller } = await import('${pathToFileURL(join(scripts, 'install-local.mjs'))}');
        const { platformDriver } = await import('${pathToFileURL(join(scripts, 'local-install-platform.mjs'))}');
        const driver = { ...platformDriver(process.argv[1]), trustCertificate: async () => {} };
        await runInstaller('install', { driver });`,
        local,
      ],
      { cwd: '/' },
    );
  const support = join(homedir(), 'Library/Application Support/TrioBridge AI');
  const updates = join(support, 'updates');
  const bundle = join(homedir(), 'Applications/TrioBridge AI.app');
  const windowApp = join(bundle, 'Contents/Resources/app');
  const active = async () =>
    JSON.parse(await readFile(join(local, 'installation.json'), 'utf8')).active;
  const paneApp = async () => join(local, 'versions', await active(), 'app');
  const ageWindow = async () => {
    await age(windowApp, 'shared');
    await execute('/usr/bin/codesign', ['--force', '--sign', '-', bundle]);
  };
  const picture = async (name) => {
    await mkdir(join(work, 'pictures'), { recursive: true });
    await execute('/usr/sbin/screencapture', ['-x', join(work, `pictures/${name}.png`)]).catch(
      () => {},
    );
  };
  try {
    assert.match(await command('Install.command'), /安装完成/);
    assert.match((await enablePane()).stdout, /安装完成/);

    // The pane, asked as its page asks. The window isn't open, so it is updated as well.
    const before = await active();
    await age(await paneApp(), 'scripts');
    await ageWindow();
    const service = `gui/${process.getuid()}/ai.triobridge.local-service`;
    await execute('/bin/launchctl', ['kickstart', '-k', service]);
    const ca = await readFile(join(local, 'certificates/server.crt'));
    const token = await getOrCreateLocalCapability(sharedModelsDirectory());
    const ask = (action) =>
      new Promise((done, fail) => {
        const headers = {
          Origin: 'https://localhost:3000',
          'Content-Type': 'application/json',
          'X-TrioBridge-Local-Token': token,
        };
        const url = `https://localhost:3000/local-app/${action}`;
        const call = request(url, { method: 'POST', headers, ca, timeout: 20000 }, async (res) => {
          const body = [];
          for await (const chunk of res) body.push(chunk);
          if (res.statusCode === 200) done(JSON.parse(Buffer.concat(body)));
          else fail(Error('HTTP ' + res.statusCode));
        });
        call.on('error', fail);
        call.end('{}');
      });
    const quietly = () => ask('state').catch(() => undefined);
    await until(async () => (await quietly())?.version === OLD, 'the older pane');
    assert.equal((await ask('check')).available, true);
    await ask('install');
    const state = await until(
      async () => {
        const now = await quietly();
        assert.equal(now?.error, undefined);
        return now?.version === version && now;
      },
      'the new pane',
      120,
    );
    assert.equal(state.available, false);
    assert.notEqual(await active(), before);
    await until(async () => (await versionOf(windowApp)) === version, 'the window behind it');
    const left = () => readdir(updates).then((names) => names.sort().join());
    await until(
      async () => (await left()) === 'update.log,updates.json',
      'the unpacked files to go',
    );
    console.log('The pane updated itself, and the closed window with it.');

    // The window, in the shipped program. It can't be driven from outside, so the older page
    // clicks Update by itself.
    await ageWindow();
    const page = await readFile(join(windowApp, 'ui/offline.html'), 'utf8');
    const [, script] = /<script[^>]+src="\.\/([^"]+\.js)"/.exec(page);
    const entry = join(windowApp, 'ui', script);
    await writeFile(
      entry,
      (await readFile(entry, 'utf8')) +
        "\n;setTimeout(() => window.trioWorkbench.host === 'word' && window.trioWorkbench.app('install'), 4000);\n",
    );
    await execute('/usr/bin/codesign', ['--force', '--sign', '-', bundle]);
    const programs = async () => {
      const { stdout } = await execute('/bin/ps', ['-axww', '-o', 'pid=,command=']);
      return stdout
        .split('\n')
        .map((line) =>
          /^\s*(\d+) (.+\/TrioBridge AI\.app\/Contents\/MacOS\/TrioBridge AI.*)$/.exec(line),
        )
        .filter(Boolean)
        .map(([, pid, text]) => ({ pid, text }));
    };
    await execute('/usr/bin/open', ['-a', bundle, '--args', '--office=word', '--office=excel']);
    const [old] = await until(async () => {
      const running = await programs();
      return running.length === 1 && running;
    }, 'the older window');
    const [next] = await until(
      async () => {
        const running = await programs();
        return running.length === 1 && running[0].pid !== old.pid && running;
      },
      'the new window to take over',
      120,
    );
    assert.match(next.text, /--office=(?:word|excel) --office=(?:word|excel)$/);
    assert.equal(await versionOf(windowApp), version);
    const look = await buildWindowCheck(join(work, 'window-check'));
    const count = async () => Number((await execute(look, ['--windows', next.pid])).stdout);
    await until(async () => (await count()) === 2, 'both windows to be back');
    await until(
      async () => (await left()) === 'update.log,updates.json',
      'the unpacked files to go',
    );
    await picture('updated');
    process.kill(Number(next.pid));
    await until(async () => !(await programs()).length, 'the window to close');
    console.log('The window updated itself and opened again, for both apps.');
  } catch (error) {
    await picture('update-failed');
    const { stdout } = await execute('/bin/ps', ['-axww', '-o', 'pid=,lstart=,command=']);
    console.error(
      stdout
        .split('\n')
        .filter((line) => /triobridge/i.test(line))
        .join('\n'),
    );
    const about = 'process == "TrioBridge AI" OR eventMessage CONTAINS "ai.triobridge.workbench"';
    const told = ['show', '--last', '4m', '--style', 'compact', '--predicate', about];
    const log = await execute('/usr/bin/log', told, { maxBuffer: 1e8 }).catch(() => ({
      stdout: '',
    }));
    const lines = log.stdout
      .split('\n')
      .filter((line) => !/runningboard/.test(line))
      .slice(-90);
    console.error(lines.map((line) => line.slice(0, 400)).join('\n'));
    for (const file of [join(updates, 'update.log'), join(local, 'logs/service-error.log')])
      console.error(await readFile(file, 'utf8').catch(() => `No ${file}.`));
    throw error;
  } finally {
    await execute('/usr/bin/pkill', ['-x', 'TrioBridge AI']).catch(() => {});
    await command('Disable-Embedded-Taskpane.command').catch(console.error);
    await command('Uninstall.command').catch(console.error);
  }
  for (const path of [bundle, updates, local]) assert.ok(await gone(path), path);
}

async function onWindows() {
  const { openWindow } = await import('./windows/windows-check.mjs');
  const folder = join(work, 'update-check');
  await mkdir(folder, { recursive: true });
  await execute('tar.exe', ['-xf', resolve('dist-install', name), '-C', folder]);
  const setup = (...options) => execute(join(folder, 'Setup.exe'), options);
  const data = join(process.env.LOCALAPPDATA, 'TrioBridgeAI');
  const updates = join(data, 'updates');
  const installed = join(data, 'Workbench');
  const app = join(installed, 'resources/app');
  const setups = async (then = '') =>
    (
      await execute('powershell.exe', [
        '-NoProfile',
        '-Command',
        `@(Get-Process Setup -ErrorAction SilentlyContinue | Where-Object Path -like '${updates}*'${then}).Count`,
      ])
    ).stdout.trim();
  try {
    await setup();
    await age(app, 'shared');
    const window = await openWindow(installed, 'word', join(work, 'update-webview'));
    const ask = (action) => window.evaluate(`window.trioWorkbench.app('${action}')`);
    try {
      const state = await ask('check');
      assert.deepEqual([state.version, state.available], [OLD, true]);
      await ask('install');
      await until(
        async () => {
          const now = await ask('state');
          assert.equal(now.error, undefined);
          return now.waiting && !now.installing;
        },
        'setup to wait for the window to close',
        120,
      );
      // A second click doesn't start another one.
      await ask('install');
      await pause(2000);
      assert.equal(await setups(), '1');
      assert.equal(await versionOf(app), OLD, 'Replaced while it was open.');
    } finally {
      assert.equal(await window.close(), true, 'The window left its worker behind.');
    }
    await until(async () => (await versionOf(app)) === version, 'the new version', 90);
    await until(() => gone(join(updates, 'waiting')), 'setup to be done');
    // It says so in a message, and ends once that is closed.
    await until(
      async () =>
        (await setups(
          " | Where-Object MainWindowTitle -eq 'TrioBridge AI' | ForEach-Object { [void]$_.CloseMainWindow(); $_ }",
        )) === '1',
      'the message that it is done',
    );
    await until(async () => (await setups()) === '0', 'setup to end');
    const again = await openWindow(installed, 'word', join(work, 'update-webview'));
    try {
      const { version: running } = await again.evaluate(
        "window.trioWorkbench.app('daily', { daily: false })",
      );
      assert.equal(running, version);
    } finally {
      await again.close();
    }
    console.log('Setup waited until the window was closed, updated it, and said so.');
  } finally {
    await setup('--uninstall').catch(console.error);
  }
  for (const path of [installed, updates]) assert.ok(await gone(path), path);
}

try {
  await (mac ? onMac() : onWindows());
} finally {
  server.closeAllConnections();
  server.close();
  await rm(join(work, 'update-check'), { recursive: true, force: true, maxRetries: 5 }).catch(
    () => {},
  );
}
