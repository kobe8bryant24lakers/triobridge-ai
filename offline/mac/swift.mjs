import { execFileSync } from 'node:child_process';

/** The oldest macOS that Node, and so the workspace, runs on. Swift would build for this Mac's. */
export const OLDEST_MACOS = '13.5';

/** Compiles Swift files into one program for `arch`, as Node names it. */
export function buildSwift(sources, output, arch) {
  const target = `${arch === 'arm64' ? 'arm64' : 'x86_64'}-apple-macosx${OLDEST_MACOS}`;
  execFileSync('xcrun', ['swiftc', '-O', '-target', target, ...sources, '-o', output], {
    stdio: 'inherit',
  });
}
