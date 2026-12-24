import { execFile } from 'node:child_process';
import { rm } from 'node:fs/promises';
import { join } from 'node:path';
import { promisify } from 'node:util';

/** The largest an installer may be, in bytes: a little above what each system needs. */
export const SIZE_LIMITS = { win32: 45e6, darwin: 35e6 };
/** What the Mac commands unpack: the window, the Services entry and the pane. */
export const MAC_ARCHIVE = 'TrioBridge.tar.xz';

/**
 * Packs files of `directory` into one .tar.xz and removes them. A ZIP compresses programs badly;
 * this takes a third less, and every Mac can unpack it with its own tar.
 */
export async function packTogether(directory, archive, names) {
  await promisify(execFile)(
    '/usr/bin/tar',
    [
      '--no-xattrs',
      '--no-mac-metadata',
      // Some versions of macOS report a file they have just written as full of holes, and tar
      // would believe it. The checks after the build would notice, but the build would fail.
      '--no-read-sparse',
      ...['--uid', '0', '--gid', '0', '--uname', '', '--gname', ''],
      ...['--options', 'xz:compression-level=9'],
      ...['-cJf', archive, '-C', directory, '--', ...names],
    ],
    { env: { ...process.env, COPYFILE_DISABLE: '1' } },
  );
  for (const name of names) await rm(join(directory, name), { recursive: true });
}
