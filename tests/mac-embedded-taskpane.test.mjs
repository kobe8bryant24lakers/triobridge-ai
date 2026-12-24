import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import {
  copyFile,
  mkdtemp,
  mkdir,
  readFile,
  readdir,
  realpath,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import {
  addMacEmbeddedTaskpane,
  EMBEDDED_COMMANDS,
  EMBEDDED_DIRECTORY,
  EMBEDDED_README,
  embeddedTaskpaneLauncher,
} from '../offline/mac/embedded-taskpane.mjs';
import { shareNode } from '../offline/mac/app.mjs';
import { MAC_ARCHIVE, packTogether } from '../offline/pack.mjs';
import { verifyPackage } from '../scripts/local-install-files.mjs';
import { sharedModelsDirectory } from '../scripts/shared-model-store.mjs';

const execute = promisify(execFile);
const repository = dirname(dirname(fileURLToPath(import.meta.url)));
async function temporary(t) {
  const directory = await mkdtemp(join(await realpath(tmpdir()), 'triobridge embedded test '));
  t.after(() => rm(directory, { recursive: true, force: true }));
  return directory;
}

test(
  'embedded control commands unpack and invoke only their packaged installer, leave nothing behind, preserve exit status and quote paths',
  {
    skip: process.platform === 'win32',
  },
  async (t) => {
    const directory = await temporary(t);
    const runtime = join(directory, EMBEDDED_DIRECTORY, 'runtime');
    await mkdir(runtime, { recursive: true });
    // Execute the real generated shell wrappers with an inert recording executable.
    // No installer module, user directory, Keychain or LaunchAgent is accessed.
    await writeFile(
      join(runtime, 'node'),
      '#!/bin/bash\nprintf "%s\\n" "$@"\nexit "${TRIO_TEST_EXIT:-0}"\n',
      { mode: 0o755 },
    );
    const archive = join(directory, MAC_ARCHIVE);
    await execute('tar', ['-cJf', archive, '-C', directory, EMBEDDED_DIRECTORY]);
    await rm(join(directory, EMBEDDED_DIRECTORY), { recursive: true });
    const scratch = join(directory, 'a scratch folder');
    await mkdir(scratch);
    const env = { ...process.env, TMPDIR: scratch };
    for (const [file, action] of Object.entries(EMBEDDED_COMMANDS)) {
      const launcher = join(directory, file);
      await writeFile(launcher, embeddedTaskpaneLauncher(action), { mode: 0o755 });
      const { stdout } = await execute('/bin/bash', [launcher], { cwd: tmpdir(), env });
      assert.match(stdout, /共享|独立/);
      const [, unpacked] = new RegExp(
        `^(.+)/${EMBEDDED_DIRECTORY}/app/scripts/install-local\\.mjs\\n${action}\\n$`,
        'm',
      ).exec(stdout);
      assert.ok(unpacked.startsWith(join(scratch, 'triobridge-pane.')), unpacked);
      await assert.rejects(
        execute('/bin/bash', [launcher], { env: { ...env, TRIO_TEST_EXIT: '17' } }),
        (error) => error.code === 17,
      );
      assert.deepEqual(await readdir(scratch), []);
    }
    // A download that broke off, and a command taken out of the ZIP on its own, say so.
    const [first] = Object.keys(EMBEDDED_COMMANDS);
    const failsWith = (words) =>
      assert.rejects(
        execute('/bin/bash', [join(directory, first)], { env }),
        (error) => error.code === 1 && error.stdout.includes(words),
      );
    await writeFile(archive, (await readFile(archive)).subarray(0, 60));
    await failsWith('安装包已损坏或不完整，请重新下载。');
    await rm(archive);
    await failsWith('请先完整解压安装包');
    assert.deepEqual(await readdir(scratch), []);
    assert.throws(() => embeddedTaskpaneLauncher('install; unexpected'), /Unknown/);
  },
);

test('standalone installation stays certificate-free and the optional component discloses its network requirement', async () => {
  const standalone = await readFile(join(repository, 'offline/mac/Install.command'), 'utf8');
  assert.doesNotMatch(standalone, /install-local\.mjs|add-trusted-cert|launchctl|runtime\/node/);
  assert.match(embeddedTaskpaneLauncher('install'), /HTTPS 证书/);
  assert.match(embeddedTaskpaneLauncher('install'), /需要联网加载微软 Office\.js/);
  assert.match(EMBEDDED_README, /浏览器缓存不保证断网可用/);
  assert.match(
    EMBEDDED_README,
    /先运行 Disable-Embedded-Taskpane\.command，再运行 Uninstall\.command/,
  );
});

test(
  'Mac desktop ZIP component contains the current taskpane, verified runtime and shared credential implementation',
  {
    skip: process.platform !== 'darwin',
    timeout: 120_000,
  },
  async (t) => {
    const payload = await temporary(t);
    await writeFile(join(payload, 'standalone-sentinel'), 'independent workbench');
    await addMacEmbeddedTaskpane({ root: repository, payload, arch: process.arch });
    assert.equal(
      await readFile(join(payload, 'standalone-sentinel'), 'utf8'),
      'independent workbench',
    );
    // It travels in one archive with the window's app, whose Node is the same program. The
    // archive holds that once: the pane's is a link to it.
    const helpers = join(payload, 'TrioBridge AI.app/Contents/Helpers');
    await mkdir(helpers, { recursive: true });
    await copyFile(join(payload, EMBEDDED_DIRECTORY, 'runtime/node'), join(helpers, 'node'));
    await shareNode(join(payload, 'TrioBridge AI.app'), join(payload, EMBEDDED_DIRECTORY));
    const archive = join(payload, MAC_ARCHIVE);
    await packTogether(payload, archive, ['TrioBridge AI.app', EMBEDDED_DIRECTORY]);
    const { stdout: listing } = await execute('/usr/bin/tar', ['-tvf', archive]);
    assert.match(listing, /runtime\/node link to TrioBridge AI\.app\/Contents\/Helpers\/node/);
    assert.deepEqual(
      (await readdir(payload)).sort(),
      [
        ...Object.keys(EMBEDDED_COMMANDS),
        MAC_ARCHIVE,
        'Embedded-Taskpane-README.txt',
        'standalone-sentinel',
      ].sort(),
    );
    // The real command with the real runtime, in a home folder that never had the pane, and
    // unpacking where macOS does by default: a path with a link in it.
    const { stdout: restarted } = await execute(
      '/bin/bash',
      [join(payload, 'Restart-Embedded-Taskpane.command')],
      { env: { PATH: process.env.PATH, HOME: await temporary(t), TMPDIR: tmpdir() } },
    );
    assert.match(restarted, /未找到本机共享版安装/);
    await execute('/usr/bin/tar', ['-xJf', archive, '-C', payload]);
    const component = join(payload, EMBEDDED_DIRECTORY);
    const metadata = await verifyPackage(component, 'darwin', process.arch);
    assert.equal(
      metadata.version,
      JSON.parse(await readFile(join(repository, 'package.json'), 'utf8')).version,
    );
    const manifest = await readFile(join(component, 'app/manifest.xml'), 'utf8');
    assert.match(manifest, /https:\/\/localhost:3000\/\?office=1/);
    for (const host of ['Document', 'Workbook', 'Presentation'])
      assert.ok(manifest.includes(`Name="${host}"`));
    assert.doesNotMatch(manifest, /local-token=/);
    for (const script of [
      'shared-model-store.mjs',
      'shared-model-vault.mjs',
      'model-protocol.mjs',
      'install-local.mjs',
    ]) {
      assert.deepEqual(
        await readFile(join(component, 'app/scripts', script)),
        await readFile(join(repository, 'scripts', script)),
      );
    }
    const assets = join(component, 'app/dist/assets');
    const javascript = (
      await Promise.all(
        (await readdir(assets))
          .filter((file) => file.endsWith('.js'))
          .map((file) => readFile(join(assets, file), 'utf8')),
      )
    ).join('\n');
    assert.ok(javascript.includes('https://appsforoffice.microsoft.com/lib/1/hosted/office.js'));
    assert.equal(
      await readFile(join(payload, 'Embedded-Taskpane-README.txt'), 'utf8'),
      EMBEDDED_README,
    );
    for (const file of Object.keys(EMBEDDED_COMMANDS))
      assert.ok((await stat(join(payload, file))).mode & 0o100);

    // Load modules and the native binding from the packaged Node without touching secrets.
    const storeUrl = pathToFileURL(join(component, 'app/scripts/shared-model-store.mjs')).href;
    const vaultUrl = pathToFileURL(join(component, 'app/scripts/shared-model-vault.mjs')).href;
    const { stdout } = await execute(
      join(component, 'runtime/node'),
      [
        '--input-type=module',
        '-e',
        `
    import { sharedModelsDirectory } from ${JSON.stringify(storeUrl)};
    import { createNativeModelVault } from ${JSON.stringify(vaultUrl)};
    const { AsyncEntry } = await import('@napi-rs/keyring');
    console.log(JSON.stringify({ directory: sharedModelsDirectory(), vault: createNativeModelVault().kind, binding: typeof AsyncEntry }));
  `,
      ],
      { cwd: join(component, 'app') },
    );
    assert.deepEqual(JSON.parse(stdout), {
      directory: sharedModelsDirectory('darwin'),
      vault: 'macos-keychain',
      binding: 'function',
    });
  },
);
