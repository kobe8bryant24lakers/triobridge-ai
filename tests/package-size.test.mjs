import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import {
  lstat,
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  readlink,
  rm,
  symlink,
  writeFile,
} from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { packTogether, SIZE_LIMITS } from '../offline/pack.mjs';
import { trimElectron } from '../offline/trim-electron.mjs';

async function temporary(t) {
  const directory = await mkdtemp(join(tmpdir(), 'triobridge size '));
  t.after(() => rm(directory, { recursive: true, force: true }));
  return directory;
}
async function tree(root, files) {
  for (const file of files) {
    await mkdir(dirname(join(root, file)), { recursive: true });
    await writeFile(join(root, file), file);
  }
}
/** Every file under `root`, by its path from there. */
const files = async (root) =>
  (await readdir(root, { recursive: true, withFileTypes: true }))
    .filter((entry) => entry.isFile())
    .map((entry) =>
      join(entry.parentPath, entry.name)
        .slice(root.length + 1)
        .replaceAll('\\', '/'),
    )
    .sort();

const FRAMEWORK =
  'Electron.app/Contents/Frameworks/Electron Framework.framework/Versions/A/Resources';

test('Windows loses the languages nothing here uses and the WebGPU compiler, and nothing else', async (t) => {
  const root = await temporary(t);
  const kept = [
    'electron.exe',
    'LICENSES.chromium.html',
    // A PC without a usable graphics driver draws the window with these.
    'vk_swiftshader.dll',
    'vulkan-1.dll',
    'd3dcompiler_47.dll',
    'locales/en-GB.pak',
    'locales/en-US.pak',
    'locales/zh-CN.pak',
    'locales/zh-TW.pak',
    'resources.pak',
  ];
  await tree(root, [
    ...kept,
    'dxcompiler.dll',
    'locales/de.pak',
    'locales/ja.pak',
    'locales/pt-BR.pak',
  ]);
  await trimElectron(root, 'win32');
  assert.deepEqual(await files(root), [...kept].sort());
});

test('a Mac loses the languages in both places, with every English and Chinese one kept', async (t) => {
  const root = await temporary(t);
  const kept = [
    `${FRAMEWORK}/en.lproj/locale.pak`,
    `${FRAMEWORK}/en_GB.lproj/locale.pak`,
    `${FRAMEWORK}/zh_CN.lproj/locale.pak`,
    `${FRAMEWORK}/zh_CN_FEMININE.lproj/locale.pak`,
    `${FRAMEWORK}/zh_TW.lproj/locale.pak`,
    `${FRAMEWORK}/resources.pak`,
    'Electron.app/Contents/Frameworks/Electron Framework.framework/Versions/A/Libraries/libvk_swiftshader.dylib',
    'Electron.app/Contents/Resources/electron.icns',
    'Electron.app/Contents/Resources/en.lproj/keep',
    'Electron.app/Contents/Resources/zh_CN.lproj/keep',
  ];
  await tree(root, [
    ...kept,
    'LICENSE',
    'LICENSES.chromium.html',
    `${FRAMEWORK}/de.lproj/locale.pak`,
    `${FRAMEWORK}/es_419.lproj/locale.pak`,
    'Electron.app/Contents/Resources/de.lproj/gone',
  ]);
  await trimElectron(root, 'darwin');
  // Only the app itself is packed, so the licences of what is in it go inside.
  assert.deepEqual(
    await files(root),
    [
      ...kept,
      'Electron.app/Contents/Resources/LICENSE.electron.txt',
      'Electron.app/Contents/Resources/LICENSES.chromium.html',
    ].sort(),
  );
});

test('a new Electron that keeps things elsewhere stops the build', async (t) => {
  const root = await temporary(t);
  await tree(root, ['electron.exe', 'locales/en-US.pak', 'locales/zh-CN.pak', 'locales/de.pak']);
  await assert.rejects(trimElectron(root, 'win32'), /dxcompiler\.dll/);
  await tree(root, ['dxcompiler.dll']);
  await rm(join(root, 'locales/zh-CN.pak'));
  await assert.rejects(trimElectron(root, 'win32'), /zh-CN/);
  await assert.rejects(trimElectron(root, 'darwin'), /lproj|ENOENT/);
});

test(
  'an archive keeps links and programs, without what macOS adds to files',
  { skip: process.platform !== 'darwin' },
  async (t) => {
    const root = await temporary(t);
    const app = join(root, 'Tool.app/Contents');
    await mkdir(join(app, 'Versions/A'), { recursive: true });
    await writeFile(join(app, 'Versions/A/tool'), '#!/bin/sh\n', { mode: 0o755 });
    await symlink('A', join(app, 'Versions/Current'));
    await writeFile(join(root, 'Tool.app/note 说明.txt'), '说明');
    execFileSync('/usr/bin/xattr', [
      '-w',
      'com.apple.quarantine',
      '0083;00000000;Test;',
      join(app, 'Versions/A/tool'),
    ]);
    const archive = join(root, 'Tool.tar.xz');
    await packTogether(root, archive, ['Tool.app']);
    // Packed, the originals would only take the space again.
    assert.deepEqual(await readdir(root), ['Tool.tar.xz']);

    const names = execFileSync('/usr/bin/tar', ['-tf', archive], { encoding: 'utf8' });
    assert.doesNotMatch(names, /\._/);
    execFileSync('/usr/bin/tar', ['-xJf', archive, '-C', root]);
    assert.equal(await readlink(join(app, 'Versions/Current')), 'A');
    assert.ok((await lstat(join(app, 'Versions/A/tool'))).mode & 0o100);
    assert.equal(await readFile(join(root, 'Tool.app/note 说明.txt'), 'utf8'), '说明');
    assert.doesNotMatch(
      execFileSync('/usr/bin/xattr', [join(app, 'Versions/A/tool')], { encoding: 'utf8' }),
      /quarantine/,
    );
  },
);

test('the packages have a limit, well under what they were', () => {
  assert.ok(SIZE_LIMITS.win32 <= 150e6);
  assert.ok(SIZE_LIMITS.darwin <= 125e6);
});

test('the Mac installer unpacks the workbench before it touches what is installed', async () => {
  const script = await readFile(new URL('../offline/mac/Install.command', import.meta.url), 'utf8');
  const at = (text) => {
    const index = script.indexOf(text);
    assert.ok(index >= 0, `Install.command should have: ${text}`);
    return index;
  };
  const unpack = at('/usr/bin/tar -xJf Workbench.tar.xz');
  assert.ok(unpack < at('/usr/bin/codesign --verify --deep --strict'));
  assert.ok(at('/usr/bin/codesign --verify --deep --strict') < at('mv "$app" "$stage/old-app"'));
  // It says what is wrong when only the script was taken out of the ZIP.
  assert.ok(at('请先完整解压安装包') < unpack);
  at('安装包已损坏或不完整，请重新下载。');
});

test('nothing sends people to a WebView2 installer in the ZIP any more', async () => {
  for (const file of [
    'offline/windows/TaskPane.cs',
    'offline/windows/build-taskpane.mjs',
    'README.md',
    'README.zh-CN.md',
    'docs/index.html',
    'docs/zh-CN.html',
  ]) {
    const text = await readFile(new URL('../' + file, import.meta.url), 'utf8');
    const old =
      /RuntimeInstaller|(?:offline WebView2|WebView2 offline) installer|(?:内的|WebView2 )离线安装程序/;
    assert.equal(old.exec(text.replace(/\s+/g, ' '))?.[0], undefined, file);
  }
  const pane = await readFile(new URL('../offline/windows/TaskPane.cs', import.meta.url), 'utf8');
  assert.match(pane, /https:\/\/go\.microsoft\.com\/fwlink\/p\/\?LinkId=2124703/);
});
