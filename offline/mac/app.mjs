import { execFileSync } from 'node:child_process';
import { copyFile, link, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { addNodeRuntime } from '../../scripts/build-local-installers.mjs';
import { buildSwift, OLDEST_MACOS } from './swift.mjs';
import { WINDOW_SOURCES } from './window-driver.mjs';

const here = import.meta.dirname;

/** A property list, from the kinds of value that ours hold. */
export function plist(value) {
  const text = (words) => words.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const write = (item) =>
    typeof item === 'string'
      ? `<string>${text(item)}</string>`
      : typeof item === 'boolean'
        ? `<${item}/>`
        : Array.isArray(item)
          ? `<array>${item.map(write).join('')}</array>`
          : `<dict>${Object.entries(item)
              .map(([key, entry]) => `<key>${text(key)}</key>${write(entry)}`)
              .join('')}</dict>`;
  return `<?xml version="1.0" encoding="UTF-8"?><plist version="1.0">${write(value)}</plist>`;
}
const sign = (bundle) => execFileSync('/usr/bin/codesign', ['--force', '--sign', '-', bundle]);
const versions = (version) => ({
  CFBundleVersion: version,
  CFBundleShortVersionString: version,
  LSMinimumSystemVersion: OLDEST_MACOS,
});

/** Builds the window's app around `stageApp`, which puts the page and the worker in a folder. */
export async function buildMacApp({ app, arch, version, stageApp }) {
  const contents = join(app, 'Contents');
  const resources = join(contents, 'Resources');
  for (const folder of ['MacOS', 'Resources'])
    await mkdir(join(contents, folder), { recursive: true });
  await stageApp(join(resources, 'app'));
  // One script: it can't load another.
  const helper = ['office-mac.js', 'workbook-mac.js', 'document-mac.js'].map((file) =>
    readFile(join(here, file), 'utf8'),
  );
  await writeFile(
    join(resources, 'app/native/office-mac.js'),
    (await Promise.all(helper)).join('\n'),
  );
  await copyFile(join(here, '../icons/TrioBridge.icns'), join(resources, 'TrioBridge.icns'));
  // Its maker's signature stays on it: the keychain knows the program that reads the keys by it.
  await addNodeRuntime('darwin', arch, {
    program: join(contents, 'Helpers/node'),
    license: join(resources, 'LICENSE.node.txt'),
  });
  await writeFile(
    join(contents, 'Info.plist'),
    plist({
      CFBundleIdentifier: 'ai.triobridge.workbench',
      CFBundleName: 'TrioBridge AI',
      CFBundleExecutable: 'TrioBridge AI',
      CFBundleIconFile: 'TrioBridge',
      CFBundlePackageType: 'APPL',
      ...versions(version),
      // The system's own dialogs then speak the person's language.
      CFBundleDevelopmentRegion: 'zh_CN',
      CFBundleLocalizations: ['zh_CN', 'en'],
      NSHighResolutionCapable: true,
      NSAppleEventsUsageDescription: '读取你选择的 Office 内容，并在确认后写入当前文档。',
    }),
  );
  buildSwift(
    [join(here, 'window/main.swift'), ...WINDOW_SOURCES],
    join(contents, 'MacOS/TrioBridge AI'),
    arch,
  );
  sign(app);
}

/** The entry in the Services menu of Word, Excel and PowerPoint. */
export async function buildMacService({ service, arch, version }) {
  const contents = join(service, 'Contents');
  await mkdir(join(contents, 'MacOS'), { recursive: true });
  const offices = { Word: 'com.microsoft.Word', Excel: 'com.microsoft.Excel' };
  offices.PowerPoint = 'com.microsoft.Powerpoint';
  await writeFile(
    join(contents, 'Info.plist'),
    plist({
      CFBundleIdentifier: 'ai.triobridge.workbench.service',
      CFBundleExecutable: 'TrioBridgeService',
      CFBundleName: 'TrioBridge Office Services',
      CFBundlePackageType: 'APPL',
      ...versions(version),
      LSBackgroundOnly: true,
      NSServices: Object.entries(offices).map(([name, identifier]) => ({
        NSMenuItem: { default: `打开三桥 AI（${name}）` },
        NSMessage: 'openWorkbench',
        NSPortName: 'TrioBridge Office Services',
        NSUserData: name.toLowerCase(),
        NSRequiredContext: { NSApplicationIdentifier: identifier },
      })),
    }),
  );
  buildSwift(
    ['main.swift', 'Opener.swift'].map((file) => join(here, 'service', file)),
    join(contents, 'MacOS/TrioBridgeService'),
    arch,
  );
  sign(service);
}

/** The window and the pane use the same Node. One of the two then takes no room in the archive. */
export async function shareNode(app, pane) {
  const [ours, theirs] = [join(app, 'Contents/Helpers/node'), join(pane, 'runtime/node')];
  if (!(await readFile(ours)).equals(await readFile(theirs)))
    throw Error('The window and the pane were built with different Node programs.');
  await rm(theirs);
  await link(ours, theirs);
}
