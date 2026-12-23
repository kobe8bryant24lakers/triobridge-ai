// The Mac entry in the Services menu: that its helper runs on every macOS the workspace does, and
// that it opens the workspace for the right app, passes a second request on, and says so when it
// can't. A stub without a window stands in for the workspace, so nothing shows on the screen.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { buildSwift, OLDEST_MACOS } from './mac/swift.mjs';

const mac = join(dirname(fileURLToPath(import.meta.url)), 'mac');
const LSREGISTER =
  '/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister';

/** The oldest macOS a program says it runs on. */
export function oldestMacos(program) {
  const commands = execFileSync('/usr/bin/otool', ['-l', program], { encoding: 'utf8' });
  return /LC_BUILD_VERSION[\s\S]*?minos (\S+)/.exec(commands)?.[1];
}

export async function verifyService(helper) {
  if (helper) assert.equal(oldestMacos(helper), OLDEST_MACOS, 'The helper’s oldest macOS');
  const folder = await mkdtemp(join(tmpdir(), 'triobridge-service-'));
  const app = join(folder, 'Stub.app');
  const identifier = 'ai.triobridge.check.' + randomBytes(4).toString('hex');
  try {
    await mkdir(join(app, 'Contents/MacOS'), { recursive: true });
    await writeFile(
      join(app, 'Contents/Info.plist'),
      `<?xml version="1.0" encoding="UTF-8"?><plist version="1.0"><dict><key>CFBundleIdentifier</key><string>${identifier}</string><key>CFBundleExecutable</key><string>Stub</string><key>CFBundleName</key><string>Stub</string><key>CFBundlePackageType</key><string>APPL</string><key>LSBackgroundOnly</key><true/></dict></plist>`,
    );
    buildSwift(
      [join(mac, 'service-check/stub/main.swift')],
      join(app, 'Contents/MacOS/Stub'),
      process.arch,
    );
    execFileSync('/usr/bin/codesign', ['--force', '--sign', '-', app], { stdio: 'pipe' });
    const check = join(folder, 'check');
    buildSwift(
      [join(mac, 'service-check/main.swift'), join(mac, 'service/Opener.swift')],
      check,
      process.arch,
    );
    execFileSync(check, [folder, identifier], { stdio: 'inherit', timeout: 90000 });
  } finally {
    try {
      execFileSync(LSREGISTER, ['-u', app], { stdio: 'pipe' });
    } catch {
      // It was never registered.
    }
    await rm(folder, { recursive: true, force: true });
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  await verifyService(process.argv[2]);
  console.log('Verified the Mac service helper.');
}
