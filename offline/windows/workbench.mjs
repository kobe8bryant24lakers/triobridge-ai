import { execFileSync } from 'node:child_process';
import { copyFile, mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { addNodeRuntime } from '../../scripts/build-local-installers.mjs';
import { addWindowsTaskPane, compile, WEBVIEW_SDK } from './build-taskpane.mjs';

const here = import.meta.dirname;
const run = (name, args) => execFileSync(name, args, { stdio: 'inherit' });

/** Builds the folder that setup installs, and setup itself. */
export async function buildWindowsWorkbench({ root, work, payload, arch, version, stageApp }) {
  const dest = join(payload, 'Workbench');
  const app = join(dest, 'resources/app');
  await stageApp(app);
  compile('exe', join(app, 'native/Office.exe'), ['Office.cs', 'Workbook.cs', 'Document.cs'], {
    references: ['Microsoft.CSharp', 'System.Core', 'System.Web.Extensions'],
  });
  await addNodeRuntime('win32', arch, {
    program: join(dest, 'node.exe'),
    license: join(dest, 'LICENSE.node.txt'),
  });
  await addWindowsTaskPane({ root, dest });
  await mkdir(work, { recursive: true });
  const about = join(work, 'About.cs');
  await writeFile(about, `[assembly: System.Reflection.AssemblyFileVersion("${version}.0")]\n`);
  const icon = join(here, '../icons/TrioBridge.ico');
  compile('winexe', join(dest, 'TrioBridge AI.exe'), ['WebPage.cs', 'Window.cs', about], {
    references: [
      ...['System', 'System.Core', 'System.Drawing', 'System.Windows.Forms'],
      ...['System.Web.Extensions', 'Microsoft.CSharp'],
      ...WEBVIEW_SDK.map((file) => join(dest, 'pane', file)),
    ],
    options: [
      '/win32icon:' + icon,
      '/win32manifest:' + join(here, 'Window.manifest'),
      '/resource:' + icon + ',TrioBridge.ico',
    ],
  });
  await copyFile(join(here, 'Window.exe.config'), join(dest, 'TrioBridge AI.exe.config'));
  // Desktop Office uses its own bitness, whatever the processor.
  for (const [target, name] of [
    ['Win32', 'x86'],
    ['x64', 'x64'],
  ]) {
    const build = join(work, 'ribbon-' + name);
    run('cmake', ['-S', here, '-B', build, '-A', target]);
    run('cmake', ['--build', build, '--config', 'Release']);
    await copyFile(join(build, 'Release/Ribbon.dll'), join(dest, `TrioBridge.Ribbon.${name}.dll`));
  }
  await writeFile(join(dest, 'workbench.id'), 'ai.triobridge.workbench\n');
  compile('exe', join(payload, 'Setup.exe'), ['Setup.cs'], { references: ['System.Core'] });
}
