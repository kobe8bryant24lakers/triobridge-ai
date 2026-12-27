import { afterEach, beforeEach, test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import {
  chmod,
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  realpath,
  rm,
  writeFile,
} from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { isHeld, updateInstaller } from '../scripts/update-installer.mjs';

const run = promisify(execFile);
const posix = { skip: process.platform === 'win32' };
const mac = { skip: process.platform !== 'darwin' };

let root, directory;
beforeEach(async () => {
  root = await mkdtemp(join(await realpath(tmpdir()), 'triobridge update test '));
  directory = join(root, 'updates');
  await mkdir(directory);
});
afterEach(() => rm(root, { recursive: true, force: true }));

/** A package like the Mac ZIP, whose updater does what `script` says. */
async function pack(script) {
  await mkdir(join(root, 'bundle'), { recursive: true });
  await writeFile(join(root, 'bundle/update.sh'), script);
  const file = join(directory, 'package.zip');
  await rm(file, { force: true });
  await run('/usr/bin/ditto', ['-c', '-k', '--keepParent', '--norsrc', 'bundle', file], {
    cwd: root,
  });
  return file;
}

test('each computer gets the installer that was made for it', () => {
  const target = (platform, arch) =>
    updateInstaller({ where: 'window', directory, platform, arch })?.target;
  assert.equal(target('darwin', 'arm64'), 'Mac-arm64');
  assert.equal(target('darwin', 'x64'), 'Mac-x64');
  assert.equal(target('win32', 'x64'), 'Windows-x64');
  assert.equal(target('win32', 'arm64'), 'Windows-arm64');
  assert.equal(target('linux', 'x64'), undefined);
});

test(
  'on a Mac the package’s own updater installs it, and the window starts again after it',
  mac,
  async () => {
    const file = await pack(
      'echo "from $1"; echo "options [${NODE_OPTIONS:-}]"; pwd; ls "$2/bundle"; echo "$2" > "$2/../ran"',
    );
    const restarts = [];
    const { apply } = updateInstaller({
      where: 'window',
      directory,
      platform: 'darwin',
      arch: 'arm64',
      restart: async () => restarts.push((await readdir(directory)).sort()),
    });
    process.env.NODE_OPTIONS = '--no-warnings';
    try {
      await apply(file, '0.21.0');
    } finally {
      delete process.env.NODE_OPTIONS;
    }
    const folder = (await readFile(join(directory, 'ran'), 'utf8')).trim();
    assert.match(folder.slice(directory.length), /^\/[a-f0-9-]{36}$/);
    assert.equal(
      await readFile(join(directory, 'update.log'), 'utf8'),
      'from window\noptions []\n/\nupdate.sh\n',
    );
    // The package and what was unpacked are gone by the time the window starts again.
    assert.deepEqual(restarts, [['ran', 'update.log']]);
  },
);

test('an updater that fails leaves the window as it is', mac, async () => {
  const restarts = [];
  const { apply } = updateInstaller({
    where: 'window',
    directory,
    platform: 'darwin',
    arch: 'arm64',
    restart: async () => restarts.push('restart'),
  });
  await assert.rejects(apply(await pack('echo "no room"; exit 3'), '0.21.0'), { code: 'failed' });
  assert.equal(await readFile(join(directory, 'update.log'), 'utf8'), 'no room\n');
  await writeFile(join(directory, 'package.zip'), 'not a package');
  await assert.rejects(apply(join(directory, 'package.zip'), '0.21.0'), { code: 'failed' });
  assert.deepEqual(restarts, []);
  assert.deepEqual((await readdir(directory)).sort(), ['package.zip', 'update.log']);
});

test('the updater outlives the service that started it', mac, async () => {
  // It replaces that service, and launchd ends every process of a service's group with it.
  const file = await pack('ps -o pgid= -p $$ > "$2/../group"; ps -o pid= -p $$ >> "$2/../group"');
  const { apply } = updateInstaller({ where: 'pane', directory, platform: 'darwin', arch: 'x64' });
  await apply(file, '0.21.0');
  const [group, own] = (await readFile(join(directory, 'group'), 'utf8')).trim().split(/\s+/);
  assert.equal(group, own);
});

test(
  'a file that another program holds open is told from one that was left behind',
  posix,
  async () => {
    const file = join(directory, 'waiting');
    assert.equal(await isHeld(file), false);
    await writeFile(file, '');
    assert.equal(await isHeld(file), false);
    await chmod(file, 0);
    assert.equal(await isHeld(file), true);
  },
);
