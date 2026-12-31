import { execFileSync } from 'node:child_process';
import {
  chmod,
  copyFile,
  cp,
  mkdir,
  readFile,
  readdir,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildMacApp, buildMacService, shareNode } from './mac/app.mjs';
import { addMacEmbeddedTaskpane, EMBEDDED_DIRECTORY } from './mac/embedded-taskpane.mjs';
import { packTogether, MAC_ARCHIVE } from './pack.mjs';
import { buildWindowsWorkbench } from './windows/workbench.mjs';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const { platform, arch } = process;
if (!['win32', 'darwin'].includes(platform) || !['arm64', 'x64'].includes(arch))
  throw Error('Build on the matching Windows or Mac system.');
const work = join(root, 'build', `native-${platform}-${arch}`);
const payload = join(work, 'bundle');
await rm(work, { recursive: true, force: true });
await mkdir(payload, { recursive: true });
const run = (name, args, options = {}) =>
  execFileSync(name, args, { stdio: 'inherit', ...options });
const { version } = JSON.parse(await readFile(join(root, 'offline/app/package.json'), 'utf8'));

run(
  process.execPath,
  [join(root, 'node_modules/vite/bin/vite.js'), 'build', '--config', 'offline/vite.config.mjs'],
  { cwd: root },
);

/** What every window is made of besides its own program: the page, and the code behind it. */
async function stageApp(target) {
  const copy = (from, to) => cp(join(root, from), join(target, to), { recursive: true });
  await copy('offline/app', '.');
  await copy('LICENSE', 'LICENSE');
  await copy('build/native-ui', 'ui');
  await copy('public/icon.svg', 'ui/icon.svg');
  await mkdir(join(target, 'native'));
  for (const file of [
    'shared-model-store',
    'model-protocol',
    'shared-model-vault',
    'local-capability',
    'private-local-permissions',
    'model-connection-error',
    'model-storage-diagnostic',
    'updates',
    'update-installer',
    'conversation-store',
  ])
    await copy(`scripts/${file}.mjs`, `shared/${file}.mjs`);
  const binding = `keyring-${platform}-${arch}${platform === 'win32' ? '-msvc' : ''}`;
  for (const name of ['keyring', binding])
    await copy(`node_modules/@napi-rs/${name}`, `node_modules/@napi-rs/${name}`);
  // The browser export is also a self-contained ES module for the worker.
  for (const file of ['package.json', 'LICENSE', 'dist/browser/markdown-it.esm.min.mjs'])
    await copy(`node_modules/markdown-it/${file}`, `node_modules/markdown-it/${file}`);
}

const zip = join(
  root,
  'dist-install',
  `TrioBridge-AI-${platform === 'darwin' ? 'Mac' : 'Windows'}-${arch}.zip`,
);
await mkdir(dirname(zip), { recursive: true });
await rm(zip, { force: true });
if (platform === 'darwin') {
  const app = join(payload, 'TrioBridge AI.app');
  const service = join(payload, 'TrioBridge AI.service');
  await buildMacApp({ app, arch, version, stageApp });
  await buildMacService({ service, arch, version });
  await addMacEmbeddedTaskpane({ root, payload, arch });
  await shareNode(app, join(payload, EMBEDDED_DIRECTORY));
  await packTogether(
    payload,
    join(payload, MAC_ARCHIVE),
    [app, service, EMBEDDED_DIRECTORY].map((path) => basename(path)),
  );
  for (const file of ['Install.command', 'Uninstall.command', 'update.sh']) {
    await copyFile(join(root, 'offline/mac', file), join(payload, file));
    await chmod(join(payload, file), 0o755);
  }
  run('/usr/bin/ditto', ['-c', '-k', '--keepParent', '--norsrc', basename(payload), zip], {
    cwd: work,
  });
} else {
  await buildWindowsWorkbench({ root, work, payload, arch, version, stageApp });
  for (const [file, option] of Object.entries({
    'Install.cmd': '',
    'Uninstall.cmd': ' --uninstall',
  }))
    await writeFile(
      join(payload, file),
      `@echo off\r\n"%~dp0Setup.exe"${option}\r\nset trio_result=%ERRORLEVEL%\r\npause\r\nexit /b %trio_result%\r\n`,
    );
  run('tar.exe', ['-a', '-cf', zip, '--', ...(await readdir(payload)).sort()], { cwd: payload });
}
console.log(basename(zip), Math.round((await stat(zip)).size / 1e6) + ' MB');
