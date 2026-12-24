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
import { plist, shareNode } from '../offline/mac/app.mjs';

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
test('the window and the pane share one Node, and only when it is the same', async (t) => {
  const root = await temporary(t);
  const [ours, theirs] = ['Tool.app/Contents/Helpers/node', 'Pane/runtime/node'];
  await tree(root, [ours, theirs]);
  await assert.rejects(shareNode(join(root, 'Tool.app'), join(root, 'Pane')), /different Node/);
  await writeFile(join(root, theirs), ours);
  await shareNode(join(root, 'Tool.app'), join(root, 'Pane'));
  assert.equal((await lstat(join(root, ours))).ino, (await lstat(join(root, theirs))).ino);
});

test('property lists hold text as it is written', () => {
  assert.match(
    plist({ Name: 'A & B <C>', On: true, Off: false, List: [{ Menu: '打开三桥 AI（Word）' }] }),
    /<dict><key>Name<\/key><string>A &amp; B &lt;C><\/string><key>On<\/key><true\/><key>Off<\/key><false\/><key>List<\/key><array><dict><key>Menu<\/key><string>打开三桥 AI（Word）<\/string><\/dict><\/array><\/dict>/,
  );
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
  assert.ok(SIZE_LIMITS.win32 <= 45e6);
  assert.ok(SIZE_LIMITS.darwin <= 35e6);
});

test('the Mac installer unpacks the workbench before it touches what is installed', async () => {
  const script = await readFile(new URL('../offline/mac/Install.command', import.meta.url), 'utf8');
  const at = (text) => {
    const index = script.indexOf(text);
    assert.ok(index >= 0, `Install.command should have: ${text}`);
    return index;
  };
  const unpack = at('/usr/bin/tar -xJf TrioBridge.tar.xz');
  assert.ok(unpack < at('/usr/bin/codesign --verify --deep --strict'));
  assert.ok(at('/usr/bin/codesign --verify --deep --strict') < at('mv "$app" "$stage/old-app"'));
  // It says what is wrong when only the script was taken out of the ZIP.
  assert.ok(at('请先完整解压安装包') < unpack);
  at('安装包已损坏或不完整，请重新下载。');
});

test('nothing sends people to a WebView2 installer in the ZIP any more', async () => {
  for (const file of [
    'offline/windows/WebPage.cs',
    'offline/windows/Setup.cs',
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
  const pane = await readFile(new URL('../offline/windows/WebPage.cs', import.meta.url), 'utf8');
  assert.match(pane, /https:\/\/go\.microsoft\.com\/fwlink\/p\/\?LinkId=2124703/);
});
