import { readdir, rename, rm } from 'node:fs/promises';
import { join } from 'node:path';

// What Electron brings that nothing here uses. The interface is Chinese and English, so
// Chromium's own texts in other languages never show; it falls back to English for them.
// DirectX's WebGPU compiler is loaded by pages that use WebGPU. Software graphics stay: a
// computer without a usable graphics driver draws the window with them.
const LANGUAGE = { win32: /^(\w\w+)(?:-\w+)*\.pak$/, darwin: /^(\w\w+?)(?:_\w+)?\.lproj$/ };
const KEPT = { win32: ['en-US.pak', 'zh-CN.pak'], darwin: ['en.lproj', 'zh_CN.lproj'] };
const APP = 'Electron.app/Contents';

async function keepOurLanguages(directory, platform) {
  const names = (await readdir(directory)).filter((name) => LANGUAGE[platform].test(name));
  for (const name of KEPT[platform])
    if (!names.includes(name)) throw Error(`Electron has no ${name} in ${directory}.`);
  for (const name of names)
    if (!['en', 'zh'].includes(LANGUAGE[platform].exec(name)[1]))
      await rm(join(directory, name), { recursive: true });
}

/** Trims a freshly unpacked Electron, before anything in it is signed. */
export async function trimElectron(root, platform) {
  if (platform === 'win32') {
    await keepOurLanguages(join(root, 'locales'), platform);
    await rm(join(root, 'dxcompiler.dll'));
  } else {
    const resources = join(root, APP, 'Resources');
    await keepOurLanguages(resources, platform);
    await keepOurLanguages(
      join(root, APP, 'Frameworks/Electron Framework.framework/Versions/A/Resources'),
      platform,
    );
    // They lie beside the app, and only the app goes into the package.
    await rename(join(root, 'LICENSE'), join(resources, 'LICENSE.electron.txt'));
    await rename(join(root, 'LICENSES.chromium.html'), join(resources, 'LICENSES.chromium.html'));
  }
}
