import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFile, mkdir, rm, stat, readFile, readdir } from 'node:fs/promises';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { verifyPackage } from '../scripts/local-install-files.mjs';
import { MAC_ARCHIVE, SIZE_LIMITS } from './pack.mjs';
import { verifyPaneWorker } from './verify-pane-worker.mjs';
import { verifyService } from './verify-service.mjs';
const mac = process.platform === 'darwin';
const work = resolve('build', 'native-' + process.platform + '-' + process.arch);
const extracted = join(work, 'verified-archive');
const bundle = mac ? join(extracted, 'bundle') : extracted;
const archive = resolve(
  'dist-install',
  'TrioBridge-AI-' + (mac ? 'Mac' : 'Windows') + '-' + process.arch + '.zip',
);
const { size } = await stat(archive);
assert.ok(
  size <= SIZE_LIMITS[process.platform],
  `${Math.round(size / 1e6)} MB is over the limit of ${SIZE_LIMITS[process.platform] / 1e6} MB.`,
);
await rm(extracted, { recursive: true, force: true });
await mkdir(extracted, { recursive: true });
if (mac) {
  execFileSync('/usr/bin/ditto', ['-x', '-k', archive, extracted]);
  // What the commands in the ZIP unpack for themselves.
  execFileSync('/usr/bin/tar', ['-xJf', join(bundle, MAC_ARCHIVE), '-C', bundle]);
} else {
  const listing = execFileSync('tar.exe', ['-tf', archive], { encoding: 'utf8' });
  const archivePaths = listing
    .trimEnd()
    .split(/\r?\n/)
    .map((entry) => entry.replace(/\/$/, ''));
  const stagedPaths = await readdir(join(work, 'bundle'), { recursive: true });
  assert.deepEqual(
    archivePaths.sort(),
    stagedPaths.map((entry) => entry.replaceAll('\\', '/')).sort(),
    'ZIP entries must use the exact relative names of the staged installer files and directories.',
  );
  const winrar = process.env.TRIOBRIDGE_TEST_WINRAR;
  if (winrar) {
    execFileSync(winrar, ['x', '-inul', '-y', archive, extracted + '\\'], { timeout: 120000 });
    console.log('WinRAR extracted the Windows installer ZIP.');
  } else {
    execFileSync('tar.exe', ['-xf', archive, '-C', extracted]);
  }
}
const app = join(bundle, mac ? 'TrioBridge AI.app' : 'Workbench');
const resources = mac ? join(app, 'Contents/Resources/app') : join(app, 'resources/app');
const { wordMarkdownHtml } = await import(pathToFileURL(join(resources, 'word-markdown.mjs')).href);
assert.match(wordMarkdownHtml('## 标题'), /<h2\b/);
const page = await readFile(join(resources, 'ui/offline.html'), 'utf8');
for (const path of page.matchAll(/(?:src|href)="([^"]+)"/g)) {
  assert.ok(path[1].startsWith('./'));
  await stat(join(resources, 'ui', path[1]));
}
assert.ok(!page.includes('office.js'));
assert.ok(!(await readdir(resources)).includes('.env'));
await stat(join(resources, 'LICENSE'));
await stat(join(app, mac ? 'Contents/Resources' : '', 'LICENSE.node.txt'));
await stat(join(resources, 'ui/THIRD-PARTY-NOTICES.md'));
const node = mac ? join(app, 'Contents/Helpers/node') : join(app, 'node.exe');
await verifyPaneWorker(node, join(resources, 'pane-worker.mjs'));
if (mac) {
  execFileSync('/usr/bin/codesign', ['--verify', '--deep', '--strict', app]);
  // Node is still its maker's: the keychain goes by that when it is asked for a key.
  const maker =
    '=identifier node and anchor apple generic and certificate leaf[subject.OU] = HX7739G8FX';
  execFileSync('/usr/bin/codesign', ['--verify', '-R', maker, node]);
  execFileSync('/usr/bin/codesign', [
    '--verify',
    '--strict',
    join(bundle, 'TrioBridge AI.service'),
  ]);
  await verifyService(join(bundle, 'TrioBridge AI.service/Contents/MacOS/TrioBridgeService'));
  // All its scripts are in it, and the system can read them.
  const helper = join(resources, 'native/office-mac.js');
  assert.match(await readFile(helper, 'utf8'), /^function workbook\([^]*^function wordAll\(/m);
  const answer = execFileSync('/usr/bin/osascript', ['-l', 'JavaScript', helper], {
    input: '{"host":"none"}',
    encoding: 'utf8',
  });
  assert.deepEqual(JSON.parse(answer), { ok: false, message: '未知的 Office 应用。' });
  await verifyPackage(join(bundle, 'Embedded-Taskpane'), 'darwin', process.arch);
  for (const operation of ['Enable', 'Disable', 'Restart']) {
    const script = await stat(join(bundle, operation + '-Embedded-Taskpane.command'));
    assert.ok(script.mode & 0o100);
  }
  // Installs for the account it runs in, so only on a machine that is thrown away afterwards.
  if (process.env.RUNNER_ENVIRONMENT === 'github-hosted') await verifyMacInstall(bundle);
} else {
  const run = (cmd, args) => execFileSync(cmd, args, { stdio: 'pipe', encoding: 'utf8' });
  const setup = join(bundle, 'Setup.exe');
  const paneProgId = 'HKCU\\Software\\Classes\\TrioBridge.TaskPane';
  const paneClass = 'HKCU\\Software\\Classes\\CLSID\\{640D4723-A40B-46E5-A862-30C4254606D4}';
  for (const arch of ['x64', 'x86', 'arm64'])
    await stat(join(app, 'pane/runtimes/win-' + arch + '/native/WebView2Loader.dll'));
  try {
    run(setup, []);
    // The runner has WebView2, so setup finds it and has nothing to say about it.
    assert.doesNotMatch(run(setup, []), /WebView2/);
    for (const host of ['Word', 'Excel', 'PowerPoint'])
      for (const view of ['32', ...(process.arch === 'ia32' ? [] : ['64'])]) {
        const val = run('reg.exe', [
          'query',
          'HKCU\\Software\\Microsoft\\Office\\' + host + '\\Addins\\TrioBridge.Workbench',
          '/v',
          'LoadBehavior',
          '/reg:' + view,
        ]);
        assert.match(val, /0x3/);
      }
    for (const arch of ['x86', 'x64'])
      run(join(work, 'ribbon-' + arch, 'Release', 'RibbonCheck.exe'), []);
    for (const view of ['32', '64']) {
      const cls = run('reg.exe', ['query', paneProgId + '\\CLSID', '/ve', '/reg:' + view]);
      assert.match(cls, /640D4723-A40B-46E5-A862-30C4254606D4/i);
    }
    const smokeDir = join(work, 'pane-check');
    await mkdir(smokeDir, { recursive: true });
    const sdk = ['Microsoft.Web.WebView2.Core.dll', 'Microsoft.Web.WebView2.WinForms.dll'];
    for (const dll of sdk) await copyFile(join(app, 'pane', dll), join(smokeDir, dll));
    for (const bitness of ['x86', 'x64']) {
      const smoke = join(smokeDir, 'PaneCheck-' + bitness + '.exe');
      execFileSync(
        join(process.env.SystemRoot, 'Microsoft.NET/Framework/v4.0.30319/csc.exe'),
        [
          '/nologo',
          '/codepage:65001',
          '/platform:' + bitness,
          '/target:exe',
          '/main:TrioBridge.TaskPaneTests',
          '/out:' + smoke,
          '/reference:Microsoft.CSharp.dll',
          '/reference:System.Web.Extensions.dll',
          '/reference:System.Windows.Forms.dll',
          '/reference:System.Drawing.dll',
          ...sdk.map((dll) => '/reference:' + join(smokeDir, dll)),
          resolve('offline/windows/Office.cs'),
          resolve('offline/windows/Workbook.cs'),
          resolve('offline/windows/Document.cs'),
          resolve('offline/windows/WebPage.cs'),
          resolve('offline/windows/TaskPane.cs'),
          resolve('tests/native-taskpane-windows.cs'),
        ],
        { stdio: 'inherit' },
      );
      execFileSync(smoke, [], { stdio: 'inherit' });
      execFileSync(smoke, ['--registered', bitness, ...(bitness === 'x64' ? ['--webview'] : [])], {
        stdio: 'inherit',
        timeout: 90000,
      });
    }
    const result = JSON.parse(
      execFileSync(join(resources, 'native/Office.exe'), {
        input: JSON.stringify({ host: 'word', op: 'selection' }),
        encoding: 'utf8',
      }),
    );
    assert.equal(result.ok, false);
    assert.ok(result.message);
  } finally {
    run(setup, ['--uninstall']);
  }
  for (const view of ['32', '64'])
    for (const key of [paneClass, paneProgId])
      assert.throws(() => run('reg.exe', ['query', key, '/reg:' + view]), { status: 1 });
}
/** Runs the commands from the ZIP: install, install again over it, uninstall. */
async function verifyMacInstall(folder) {
  const command = (name) =>
    execFileSync('/bin/bash', [join(folder, name)], { cwd: '/', encoding: 'utf8' });
  const installed = join(homedir(), 'Applications/TrioBridge AI.app');
  const entry = join(homedir(), 'Library/Services/TrioBridge AI.service');
  for (let time = 0; time < 2; time++) {
    assert.match(command('Install.command'), /安装完成/);
    execFileSync('/usr/bin/codesign', ['--verify', '--deep', '--strict', installed]);
    execFileSync('/usr/bin/codesign', ['--verify', '--strict', entry]);
    await verifyPaneWorker(
      join(installed, 'Contents/Helpers/node'),
      join(installed, 'Contents/Resources/app/pane-worker.mjs'),
    );
    // Nothing of the unpacking or of the version before is left.
    assert.deepEqual(
      (await readdir(dirname(installed))).filter((name) => name.startsWith('.triobridge')),
      [],
    );
  }
  // The pane's commands unpack their own runtime. This account has no pane, and enabling one
  // would wait for someone to trust its certificate.
  assert.match(command('Restart-Embedded-Taskpane.command'), /未找到本机共享版安装/);
  assert.match(command('Uninstall.command'), /已移除/);
  await assert.rejects(stat(installed), { code: 'ENOENT' });
  await assert.rejects(stat(entry), { code: 'ENOENT' });
  console.log('Installed, reinstalled and removed the workbench with its own commands.');
}
console.log(
  `Verified packaged page, platform integration, and install payload (${Math.round(size / 1e6)} MB).`,
);
