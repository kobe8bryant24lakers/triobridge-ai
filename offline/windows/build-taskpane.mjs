import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, isAbsolute, join, resolve } from 'node:path';
import { unzipSync } from 'fflate';

const version = '1.0.4370.26';
const sdkSha256 = '1c0dacac84b70109b3fd42f90c53a0ba942abc3a87590d7a4e0ccd86e4a06cf4';
export const WEBVIEW_SDK = [
  'Microsoft.Web.WebView2.Core.dll',
  'Microsoft.Web.WebView2.WinForms.dll',
];

export async function stageWebViewSdk(root, pane) {
  const cache = join(root, '.cache/webview2', 'Microsoft.Web.WebView2.' + version + '.nupkg');
  const digest = (data) => createHash('sha256').update(data).digest('hex');
  let pkg = await readFile(cache).catch((e) => {
    if (e.code !== 'ENOENT') throw e;
  });
  if (!pkg || digest(pkg) !== sdkSha256) {
    const url =
      'https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/' +
      version +
      '/microsoft.web.webview2.' +
      version +
      '.nupkg';
    const response = await fetch(url, { signal: AbortSignal.timeout(120000) });
    if (!response.ok) throw Error('Unable to download the WebView2 SDK: ' + response.status);
    pkg = Buffer.from(await response.arrayBuffer());
    if (digest(pkg) !== sdkSha256) throw Error('WebView2 SDK checksum mismatch.');
    await mkdir(dirname(cache), { recursive: true });
    await writeFile(cache, pkg);
  }
  const files = new Map(WEBVIEW_SDK.map((name) => ['lib/net462/' + name, name]));
  for (const arch of ['x86', 'x64', 'arm64']) {
    const path = 'runtimes/win-' + arch + '/native/WebView2Loader.dll';
    files.set(path, path);
  }
  files.set('LICENSE.txt', 'WebView2-LICENSE.txt');
  files.set('NOTICE.txt', 'WebView2-NOTICE.txt');
  const contents = unzipSync(pkg, { filter: (file) => files.has(file.name) });
  for (const [from, to] of files) {
    if (!contents[from]) throw Error('Missing WebView2 SDK file: ' + from);
    await mkdir(dirname(join(pane, to)), { recursive: true });
    await writeFile(join(pane, to), contents[from]);
  }
}

/**
 * Compiles C# files of this folder, or others by their full path, with the compiler that is part
 * of Windows. References are its own assemblies by name, or files.
 */
export function compile(kind, output, sources, { references, options = [] }) {
  execFileSync(
    join(process.env.SystemRoot, 'Microsoft.NET/Framework/v4.0.30319/csc.exe'),
    [
      '/nologo',
      '/utf8output',
      '/codepage:65001',
      '/optimize+',
      '/platform:anycpu',
      '/target:' + kind,
      '/out:' + output,
      ...references.map((name) => '/reference:' + (isAbsolute(name) ? name : name + '.dll')),
      ...options,
      ...sources.map((file) => resolve(import.meta.dirname, file)),
    ],
    { stdio: 'inherit' },
  );
}

export async function addWindowsTaskPane({ root, dest }) {
  const pane = join(dest, 'pane');
  await stageWebViewSdk(root, pane);
  compile(
    'library',
    join(pane, 'TrioBridge.TaskPane.dll'),
    ['Office.cs', 'Workbook.cs', 'Document.cs', 'WebPage.cs', 'TaskPane.cs'],
    {
      references: [
        ...['System', 'System.Core', 'System.Drawing', 'System.Windows.Forms'],
        ...['System.Web.Extensions', 'Microsoft.CSharp'],
        ...WEBVIEW_SDK.map((file) => join(pane, file)),
      ],
    },
  );
}
