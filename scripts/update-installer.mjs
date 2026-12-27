import { execFile, spawn } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { mkdir, open, rm } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { promisify } from 'node:util';
import { sharedModelsDirectory } from './shared-model-store.mjs';
import { createUpdateActions, createUpdates, UpdateError } from './updates.mjs';

// Installs a package that scripts/updates.mjs has downloaded and checked. A version that is out
// there can't know what a later package holds, so all it does is unpack it and start the updater
// inside: `bundle/update.sh` on a Mac, `Setup.exe --update` on Windows. Both have to stay.

const run = promisify(execFile);

/** Settings for other people's Node programs must not load code into ours. */
const environment = () => {
  const { NODE_OPTIONS: _options, NODE_PATH: _path, ...rest } = process.env;
  return rest;
};
const ended = (child) =>
  new Promise((resolve, reject) => {
    child.once('error', reject);
    child.once('exit', resolve);
  });

/** Whether another program holds this file for itself, as a setup does for as long as it runs. */
export async function isHeld(file) {
  try {
    await (await open(file, 'r+')).close();
    return false;
  } catch (error) {
    return error.code !== 'ENOENT';
  }
}

/**
 * How this computer installs an update: `target` names its package, `apply` installs one, and
 * `waiting` tells whether one waits for Office to be closed. `where` is what it was asked for
 * from, "window" or "pane", and `restart` opens a window again after its program was replaced.
 */
export function updateInstaller({
  where,
  directory,
  restart = async () => {},
  platform = process.platform,
  arch = process.arch,
}) {
  /** Unpacks a package into a folder of its own with `unpack`, and hands that to `install`. */
  async function unpacked(file, unpack, install) {
    const folder = join(directory, randomUUID());
    await mkdir(folder, { mode: 0o700 });
    try {
      await unpack(folder);
      // Now: on a Mac the installer ends the service that would do it later.
      await rm(file, { force: true });
      return await install(folder);
    } catch (error) {
      await rm(folder, { recursive: true, force: true });
      if (error instanceof UpdateError) throw error;
      throw new UpdateError('failed', `The installer could not be started: ${error.message}`);
    }
  }

  if (platform === 'darwin')
    return {
      target: `Mac-${arch}`,
      async apply(file) {
        const unpack = (folder) => run('/usr/bin/ditto', ['-x', '-k', file, folder]);
        await unpacked(file, unpack, async (folder) => {
          const log = await open(join(directory, 'update.log'), 'w', 0o600);
          try {
            // In a group of its own, because it also replaces the service that may be running this.
            const updater = spawn('/bin/bash', [join(folder, 'bundle/update.sh'), where, folder], {
              cwd: '/',
              env: environment(),
              detached: true,
              stdio: ['ignore', log.fd, log.fd],
            });
            if ((await ended(updater)) !== 0)
              throw new UpdateError('failed', 'The installer reported an error.');
          } finally {
            await log.close();
          }
          await rm(folder, { recursive: true, force: true });
        });
        await restart();
      },
    };

  if (platform === 'win32') {
    const waiting = () => isHeld(join(directory, 'waiting'));
    return {
      target: `Windows-${arch}`,
      waiting,
      async apply(file) {
        // Relative names, because Windows' own tar can't open every person's folder by its path.
        const tar = join(process.env.SystemRoot, 'System32', 'tar.exe');
        const unpack = (folder) =>
          run(tar, ['-xf', join('..', basename(file))], { cwd: folder, windowsHide: true });
        await unpacked(file, unpack, async (folder) => {
          const setup = spawn(join(folder, 'Setup.exe'), ['--update'], {
            cwd: folder,
            env: environment(),
            detached: true,
            stdio: 'ignore',
            windowsHide: true,
          });
          let code;
          const end = ended(setup).then((result) => (code = result ?? 1));
          while (code === undefined && !(await waiting()))
            await Promise.race([end, new Promise((resolve) => setTimeout(resolve, 200))]);
          if (code) throw new UpdateError('failed', 'Setup reported an error.');
          setup.unref();
        });
      },
    };
  }
  return undefined;
}

/** What the page of an installed TrioBridge can ask about updates; nothing on other systems. */
export function installedUpdates({ version, where, restart }) {
  const directory = join(dirname(sharedModelsDirectory()), 'updates');
  const installer = updateInstaller({ where, directory, restart });
  return installer && createUpdateActions(createUpdates({ version, directory, ...installer }));
}
