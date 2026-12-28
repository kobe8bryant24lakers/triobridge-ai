import { createHash, createPublicKey, randomUUID, verify } from 'node:crypto';
import { mkdir, open, readFile, readdir, rename, rm, stat, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

// Newer versions of TrioBridge. Each release has `update.json`: its version, and the size and
// SHA-256 of every installer, signed with a key that isn't kept on GitHub. The app reads it once a
// day. Update downloads the installer for this computer, compares it with what was signed and
// lets it install itself. Nothing about the person or the computer is sent.

export const RELEASES = 'https://github.com/kobe8bryant24lakers/triobridge-ai/releases';
/** The public half of the releases' key: tools/release/sign.mjs has the other. */
export const RELEASE_KEY = 'MCowBQYDK2VwAyEAvFf3Z26O4/pXORPoY5XtnaQ78O5eHM1Z/Y3VoVWmFHk=';
const DAY = 24 * 60 * 60 * 1000;
/** After a day's look failed, as without a connection, the next one waits this long. */
const AGAIN = 60 * 60 * 1000;
const NOTE = 'updates.json';
/** A download, or the folder one was unpacked into. After a while nothing uses it any more. */
const LEFTOVER = /^[a-f0-9-]{36}(\.zip)?$/;
const IN_USE = 10 * 60 * 1000;

export class UpdateError extends Error {
  constructor(code, message) {
    super(message);
    this.code = code;
  }
}

/** What the page gets to know of an error: it has the words for each. */
const codeOf = (error) => (error instanceof UpdateError ? error.code : 'failed');

const VERSION = /^\d{1,4}\.\d{1,4}\.\d{1,4}$/;
/** Whether version `a` comes after `b`. Anything that isn't a plain version doesn't. */
export function isNewer(a, b) {
  if (!VERSION.test(a) || !VERSION.test(b)) return false;
  const [left, right] = [a, b].map((version) => version.split('.').map(Number));
  const at = left.findIndex((part, i) => part !== right[i]);
  return at >= 0 && left[at] > right[at];
}

const isText = (value, most) => typeof value === 'string' && value.length <= most;

/** Reads what a release says about itself. It throws unless the releases' key signed exactly this. */
export function readRelease(text, signature, key = RELEASE_KEY) {
  let genuine = false;
  try {
    genuine = verify(
      null,
      Buffer.from(text),
      createPublicKey({ key: Buffer.from(key, 'base64'), format: 'der', type: 'spki' }),
      Buffer.from(signature.trim(), 'base64'),
    );
  } catch {
    // No signature at all, or one of another kind.
  }
  if (!genuine) throw new UpdateError('untrusted', 'The signature of the release is not ours.');
  const release = JSON.parse(text);
  const files = Object.entries(release?.files ?? {});
  if (
    release?.product !== 'triobridge-ai' ||
    !VERSION.test(release.version) ||
    !files.length ||
    files.some(
      ([name, file]) =>
        !/^TrioBridge-AI-[A-Za-z0-9-]{1,40}\.zip$/.test(name) ||
        !/^[a-f0-9]{64}$/.test(file?.sha256) ||
        !Number.isSafeInteger(file.size) ||
        file.size <= 0,
    ) ||
    !['en', 'zh'].every((language) => isText(release.summary?.[language], 400))
  )
    throw new UpdateError('untrusted', 'This is not a release of TrioBridge AI.');
  return release;
}

/**
 * Looks for a newer version and installs it.
 *
 * `target` names this computer's installer, such as Mac-arm64. `directory` is private to the
 * account and keeps what was found, with its signature, so that every window needs to look only
 * once a day. `apply` gets the checked package and starts its installer; `waiting` tells whether
 * one is still waiting for Office to be closed.
 */
export function createUpdates({
  version,
  target,
  directory,
  apply,
  waiting = async () => false,
  key = RELEASE_KEY,
  base = RELEASES,
  fetcher = fetch,
  now = Date.now,
  replace = rename,
}) {
  const file = `TrioBridge-AI-${target}.zip`;
  let installing;
  /** The look at the releases that is under way, for all who ask meanwhile. */
  let looking;
  /** Why the last install didn't work. */
  let failure;

  async function get(url, signal) {
    let response;
    try {
      response = await fetcher(url, { redirect: 'follow', signal });
    } catch {
      response = undefined;
    }
    if (!response?.ok) {
      await response?.body?.cancel().catch(() => {});
      throw new UpdateError('unreachable', 'The release could not be downloaded.');
    }
    return response;
  }

  async function noted() {
    try {
      const { daily, checkedAt, triedAt, text, signature } = JSON.parse(
        await readFile(join(directory, NOTE), 'utf8'),
      );
      const note = {
        daily: daily !== false,
        ...(Number.isFinite(triedAt) && { triedAt }),
      };
      // What was kept is trusted no more than what comes over the network.
      try {
        const release = readRelease(text, signature, key);
        return {
          ...note,
          ...(Number.isFinite(checkedAt) && { checkedAt }),
          text,
          signature,
          release,
        };
      } catch {
        return note;
      }
    } catch {
      return { daily: true };
    }
  }
  async function keep({ release: _release, ...note }) {
    await mkdir(directory, { recursive: true, mode: 0o700 });
    const temporary = join(directory, `.${randomUUID()}.tmp`);
    try {
      await writeFile(temporary, JSON.stringify(note), { mode: 0o600, flag: 'wx' });
      // Windows refuses while another window reads the note or puts its own in place.
      for (let tries = 1; ; tries++)
        try {
          await replace(temporary, join(directory, NOTE));
          break;
        } catch (error) {
          if (tries > 20 || !['EPERM', 'EACCES', 'EBUSY'].includes(error.code)) throw error;
          await new Promise((resolve) => setTimeout(resolve, 50));
        }
    } finally {
      await rm(temporary, { force: true });
    }
  }
  async function says({ daily, checkedAt, release }) {
    const available = Boolean(release?.files[file]) && isNewer(release.version, version);
    const waits = await waiting();
    return {
      version,
      ...(release && { latest: release.version }),
      available,
      // Of the version to come, or of this one when it has just been installed.
      ...((available || release?.version === version) && { summary: release.summary }),
      ...(checkedAt && { checkedAt }),
      daily,
      ...(waits && { waiting: true }),
      ...(installing ? { installing } : failure && { error: failure }),
    };
  }

  function look(note) {
    looking ??= findRelease(note).finally(() => (looking = undefined));
    return looking;
  }
  async function findRelease(note) {
    const signal = AbortSignal.timeout(15_000);
    try {
      const [text, signature] = await Promise.all(
        ['update.json', 'update.json.sig'].map(async (name) =>
          (await get(`${base}/latest/download/${name}`, signal)).text().catch(() => {
            throw new UpdateError('unreachable', 'The release could not be downloaded.');
          }),
        ),
      );
      const release = readRelease(text, signature, key);
      // Whether to look daily may have been changed meanwhile.
      const { daily } = await noted();
      const found = { daily, checkedAt: now(), text, signature, release };
      // Without a note it is found all the same, and looked for again the next time.
      await keep(found).catch(() => {});
      await tidy().catch(() => {});
      return found;
    } catch (error) {
      await keep({ ...note, triedAt: now() }).catch(() => {});
      throw error;
    }
  }

  async function tidy() {
    if (installing || (await waiting())) return;
    for (const name of await readdir(directory)) {
      if (!LEFTOVER.test(name)) continue;
      const path = join(directory, name);
      const { mtimeMs } = await stat(path).catch(() => ({ mtimeMs: Date.now() }));
      if (Date.now() - mtimeMs > IN_USE)
        await rm(path, { recursive: true, force: true }).catch(() => {});
    }
  }

  async function download({ size, sha256 }, url, to, progress) {
    const stalled = new AbortController();
    let timer;
    const alive = () => {
      clearTimeout(timer);
      timer = setTimeout(() => stalled.abort(), 30_000);
    };
    const hash = createHash('sha256');
    let done = 0;
    const output = await open(to, 'wx', 0o600);
    try {
      alive();
      const { body } = await get(url, stalled.signal);
      const chunks = body[Symbol.asyncIterator]();
      for (;;) {
        let next;
        try {
          next = await chunks.next();
        } catch {
          throw new UpdateError('unreachable', 'The download broke off.');
        }
        if (next.done) break;
        alive();
        done += next.value.length;
        // It isn't the package that was signed, however long it goes on.
        if (done > size) {
          stalled.abort();
          break;
        }
        hash.update(next.value);
        await output.write(next.value);
        progress({ step: 'downloading', done, size });
      }
    } finally {
      clearTimeout(timer);
      await output.close();
    }
    if (done !== size || hash.digest('hex') !== sha256)
      throw new UpdateError('damaged', 'The package is not the one that was signed.');
  }

  return {
    /** What is known. It looks by itself once a day, unless it was told not to. */
    async state() {
      const note = await noted();
      const since = Math.min(
        now() - (note.checkedAt ?? 0),
        now() - (note.triedAt ?? 0) + DAY - AGAIN,
      );
      if (!note.daily || since < DAY) return says(note);
      return says(await look(note).catch(() => note));
    },
    /** Looks now, because somebody asked, and says why when it can't. */
    async check() {
      if (!installing) failure = undefined;
      return says(await look(await noted()));
    },
    async setDaily(daily) {
      const note = { ...(await noted()), daily: Boolean(daily) };
      await keep(note);
      return says(note);
    },
    /** Downloads the newest version for this computer, checks it, and starts its installer. */
    async install(progress = () => {}) {
      const busy = () => new UpdateError('busy', 'An update is already on its way.');
      if (installing) throw busy();
      const step = (next) => {
        installing = next;
        progress(next);
      };
      installing = { step: 'downloading' };
      failure = undefined;
      const to = join(directory, `${randomUUID()}.zip`);
      try {
        if (await waiting()) throw busy();
        const note = await noted();
        const { release } = note.release ? note : await look(note);
        const wanted = release.files[file];
        if (!wanted || !isNewer(release.version, version))
          throw new UpdateError('nothing', 'There is no newer version for this computer.');
        await mkdir(directory, { recursive: true, mode: 0o700 });
        await download(wanted, `${base}/download/v${release.version}/${file}`, to, step);
        step({ step: 'installing', done: wanted.size, size: wanted.size });
        await apply(to, release.version);
        return { version: release.version };
      } catch (error) {
        if (error.code !== 'busy') failure = codeOf(error);
        throw error;
      } finally {
        await rm(to, { force: true });
        installing = undefined;
      }
    },
  };
}

/** What a page may ask for, and what each request may hold. */
const ACTIONS = { state: [], check: [], daily: ['daily'], install: [] };

/**
 * Answers the page. Every answer is the state, with a code in `error` when something went wrong;
 * the page has the words for it. An update goes on by itself, and the page asks how far it is.
 */
export function createUpdateActions(updates) {
  const act = {
    state: () => updates.state(),
    daily: ({ daily }) => updates.setDaily(daily),
    check: () =>
      updates.check().catch(async (error) => ({
        ...(await updates.state()),
        error: codeOf(error),
      })),
    install: () => {
      updates.install().catch(() => {});
      return updates.state();
    },
  };
  return async (action, data = {}) => {
    if (
      !Object.hasOwn(ACTIONS, action) ||
      !data ||
      typeof data !== 'object' ||
      Array.isArray(data) ||
      Object.keys(data).some((name) => !ACTIONS[action].includes(name)) ||
      (action === 'daily' && typeof data.daily !== 'boolean')
    )
      throw new Error('未知的更新请求。');
    return act[action](data);
  };
}
