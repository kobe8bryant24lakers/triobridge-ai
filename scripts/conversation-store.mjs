import { randomUUID } from 'node:crypto';
import { realpathSync } from 'node:fs';
import { lstat, open, readFile, readdir, rename, rm, stat, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { ensurePrivateModelDirectory } from './local-capability.mjs';
import { sharedModelsDirectory } from './shared-model-store.mjs';

// The conversations of this account, and the requests it saved. Each conversation is a file: its
// first line says what the list needs, and each further line is a request with its answer. They
// quote documents, so nobody else on this computer can read them, and they are sent to nobody.

const DAY = 24 * 60 * 60 * 1000;
const HOSTS = ['word', 'excel', 'powerpoint'];
const ID = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/;
const SETTINGS = 'settings.json';
/** A request with its answer, a saved request and its name, and how many of them there can be. */
const MOST = { turn: 256_000, turns: 200, words: 4000, name: 80, requests: 100, title: 120 };
/** So many bytes hold the first line of a conversation, whatever its file is called. */
const HEAD = 16_384;
/** A program that died while it was writing leaves its lock behind. */
const LEFT_BEHIND = 5000;

export const conversationsDirectory = (platform) =>
  join(dirname(sharedModelsDirectory(platform)), 'conversations');

const isObject = (value) => value !== null && typeof value === 'object' && !Array.isArray(value);
const isText = (value, most) => typeof value === 'string' && value.length <= most;
const isTime = (value) => Number.isSafeInteger(value) && value > 0;
function check(good) {
  if (!good) throw new Error('未知的对话记录请求。');
}

function decoded(text) {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}
/** Where a disk of a Mac is: the one it starts from is at /. */
function volumePath(name) {
  const path = `/Volumes/${name}`;
  try {
    return realpathSync(path) === '/' ? '/' : path;
  } catch {
    return path;
  }
}
/**
 * The place of a file in one form, however an Office app writes it: as a path, an address, or on a
 * Mac with colons. A document that was never saved has none.
 */
export function placeOf(raw, volume = volumePath) {
  if (typeof raw !== 'string') return '';
  let place = raw.trim();
  // OneDrive and SharePoint don't tell capitals from small letters.
  if (/^https?:\/\//i.test(place))
    return decoded(place.split(/[?#]/)[0]).normalize('NFC').toLowerCase();
  if (/^file:/i.test(place))
    place = decoded(place.slice(5))
      .replace(/^\/\/(?:localhost)?(?=\/)/i, '')
      .replace(/^\/(?=[a-z]:)/i, '');
  place = place.normalize('NFC');
  if (/^(?:[a-z]:[\\/]|\\\\|\/\/)/i.test(place)) return place.replace(/\\/g, '/').toLowerCase();
  if (place.startsWith('/')) return place;
  const [disk, ...names] = place.split(':');
  if (!disk || !names.length) return '';
  // A slash in a name is a colon in a path.
  const path = names.map((name) => name.replace(/\//g, ':')).join('/');
  return `${volume(disk).replace(/\/$/, '')}/${path}`;
}

const titleOf = (words) => {
  const title = words.replace(/\s+/g, ' ').trim();
  return title.length > MOST.title ? `${title.slice(0, MOST.title)}…` : title;
};

/**
 * What the page asks for: `list`, `read`, `write`, `delete`, `settings`, and for saved requests
 * `save` and `forget`. Anything else is refused.
 */
export function createConversationStore({
  directory = conversationsDirectory(),
  now = Date.now,
  most = 200,
  days = 90,
} = {}) {
  let ready;
  /** Made once, for this account only. What is written into it on Windows has the same rights. */
  const prepared = () =>
    (ready ??= ensurePrivateModelDirectory(directory).catch((error) => {
      ready = undefined;
      throw error;
    }));
  const fileOf = (id) => join(directory, `${id}.jsonl`);

  /** One program at a time, and in this one call after call. */
  let queue = Promise.resolve();
  function alone(work) {
    const next = queue.then(async () => {
      await prepared();
      const lock = join(directory, '.lock');
      for (let tries = 0; ; tries++)
        try {
          await writeFile(lock, '', { flag: 'wx', mode: 0o600 });
          break;
        } catch (error) {
          // Windows refuses a file that is just being removed in the other ways.
          if (tries > 250 || !['EEXIST', 'EPERM', 'EACCES', 'EBUSY'].includes(error.code))
            throw error;
          const since = await stat(lock).then(
            ({ mtimeMs }) => Date.now() - mtimeMs,
            () => 0,
          );
          if (since > LEFT_BEHIND) await rm(lock, { force: true });
          else await delay(20);
        }
      try {
        return await work();
      } finally {
        await rm(lock, { force: true });
      }
    });
    queue = next.catch(() => {});
    return next;
  }
  /** Puts a file in the place of the one that was there, as a whole. */
  async function put(file, text) {
    const temporary = join(directory, `.${randomUUID()}.tmp`);
    try {
      await writeFile(temporary, text, { flag: 'wx', mode: 0o600 });
      // Windows refuses while another window reads it.
      for (let tries = 1; ; tries++)
        try {
          await rename(temporary, file);
          break;
        } catch (error) {
          if (tries > 20 || !['EPERM', 'EACCES', 'EBUSY'].includes(error.code)) throw error;
          await delay(50);
        }
    } finally {
      await rm(temporary, { force: true });
    }
  }

  function parsed(line) {
    try {
      const value = JSON.parse(line);
      return isObject(value) ? value : undefined;
    } catch {
      return undefined;
    }
  }
  const isHead = (head, id) =>
    head?.id === id && HOSTS.includes(head.host) && isTime(head.used) && isTime(head.began);
  /** The first line of a conversation. The others may be long. */
  async function headOf(id) {
    let handle;
    try {
      const info = await lstat(fileOf(id));
      if (!info.isFile()) return undefined;
      handle = await open(fileOf(id), 'r');
      const { buffer, bytesRead } = await handle.read(Buffer.alloc(HEAD), 0, HEAD, 0);
      const [line] = buffer.toString('utf8', 0, bytesRead).split('\n');
      const head = parsed(line);
      return isHead(head, id) ? head : undefined;
    } catch {
      return undefined;
    } finally {
      await handle?.close();
    }
  }
  async function whole(id) {
    let text;
    try {
      text = await readFile(fileOf(id), 'utf8');
    } catch (error) {
      if (error.code === 'ENOENT') return undefined;
      throw error;
    }
    const [first, ...lines] = text.split('\n');
    const head = parsed(first);
    if (!isHead(head, id)) return undefined;
    const turns = lines.map(parsed).filter((turn) => turn && ID.test(turn.id) && isTime(turn.at));
    return { head, turns };
  }

  async function settings() {
    let kept;
    try {
      kept = parsed(await readFile(join(directory, SETTINGS), 'utf8'));
    } catch {
      // There are none yet.
    }
    const requests = Array.isArray(kept?.requests) ? kept.requests.filter(isRequest) : [];
    return { on: kept?.on !== false, told: kept?.told === true, requests };
  }
  const isRequest = (one) =>
    isObject(one) &&
    ID.test(one.id) &&
    HOSTS.includes(one.host) &&
    isText(one.name, MOST.name) &&
    isText(one.words, MOST.words) &&
    Boolean(one.name.trim() && one.words.trim());
  const change = (how) =>
    alone(async () => {
      await put(join(directory, SETTINGS), JSON.stringify(how(await settings())));
      return {};
    });

  /** What a program that died left half written has words of documents in it, too. */
  async function sweep(names) {
    for (const name of names.filter((one) => one.endsWith('.tmp'))) {
      const file = join(directory, name);
      const { mtimeMs } = await stat(file).catch(() => ({ mtimeMs: Date.now() }));
      if (Date.now() - mtimeMs > LEFT_BEHIND) await rm(file, { force: true }).catch(() => {});
    }
  }
  /** The heads of all conversations, the last one first, without those whose time is over. */
  async function heads() {
    const names = await readdir(directory);
    await sweep(names);
    const ids = names
      .filter((name) => name.endsWith('.jsonl'))
      .map((name) => name.slice(0, -'.jsonl'.length))
      .filter((id) => ID.test(id));
    const all = (await Promise.all(ids.map(headOf)))
      .filter(Boolean)
      .sort((a, b) => b.used - a.used);
    const stay = all.filter(({ used }, i) => i < most && now() - used <= days * DAY);
    const gone = all.filter((head) => !stay.includes(head));
    await Promise.all(gone.map(({ id }) => rm(fileOf(id), { force: true }).catch(() => {})));
    return stay;
  }

  const FIELDS = {
    list: ['host', 'file'],
    read: ['id'],
    write: ['id', 'host', 'file', 'window', 'turn'],
    delete: ['id', 'all'],
    settings: ['on', 'told'],
    save: ['request'],
    forget: ['id'],
  };
  const isFile = (file) =>
    file === undefined ||
    (isObject(file) &&
      isText(file.name, 300) &&
      (file.place === undefined || isText(file.place, 4000)));

  const act = {
    async list({ host, file }) {
      check(HOSTS.includes(host) && isFile(file));
      await prepared();
      const open = placeOf(file?.place);
      const { on, told, requests } = await settings();
      const conversations = (await heads())
        .filter((head) => head.host === host)
        .map(({ id, name = '', place, window, began, used, count, title }) => ({
          ...{ id, name, here: Boolean(place) && place === open },
          ...(window && { window: true }),
          ...{ began, used, count, title },
        }));
      return { on, told, conversations, requests: requests.filter((one) => one.host === host) };
    },
    async read({ id }) {
      check(ID.test(id));
      await prepared();
      const kept = await whole(id);
      if (!kept) return null;
      const { host, name = '' } = kept.head;
      return { id, host, name, turns: kept.turns };
    },
    async write({ id, host, file, window, turn }) {
      check(ID.test(id) && HOSTS.includes(host) && isFile(file));
      check(
        isObject(turn) && ID.test(turn.id) && isTime(turn.at) && typeof turn.words === 'string',
      );
      const line = JSON.stringify(turn);
      check(Buffer.byteLength(line) <= MOST.turn);
      return alone(async () => {
        if (!(await settings()).on) return { kept: false };
        const before = await whole(id);
        const turns = [...(before?.turns ?? []).filter((one) => one.id !== turn.id), turn]
          .sort((a, b) => a.at - b.at)
          .slice(-MOST.turns);
        const { name, place } = file
          ? { name: file.name, place: placeOf(file.place) }
          : (before?.head ?? {});
        const head = {
          ...{ v: 1, id, host, name, place },
          ...((window === true || before?.head.window) && { window: true }),
          ...{
            began: turns[0].at,
            used: now(),
            count: turns.length,
            title: titleOf(turns[0].words),
          },
        };
        await put(fileOf(id), [head, ...turns].map((one) => JSON.stringify(one)).join('\n') + '\n');
        return { kept: true };
      });
    },
    async delete({ id, all }) {
      check(all === true ? id === undefined : ID.test(id));
      return alone(async () => {
        const names = all
          ? (await readdir(directory)).filter((name) => /\.(?:jsonl|tmp)$/.test(name))
          : [`${id}.jsonl`];
        for (const name of names) await rm(join(directory, name), { force: true });
        return {};
      });
    },
    async settings({ on, told }) {
      check([on, told].every((value) => value === undefined || typeof value === 'boolean'));
      return change((kept) => ({
        ...kept,
        ...(on !== undefined && { on }),
        ...(told !== undefined && { told }),
      }));
    },
    async save({ request }) {
      check(isRequest(request));
      const { id, host, name, words } = request;
      const own = { id, host, name: name.trim(), words };
      return change(({ requests, ...kept }) => ({
        ...kept,
        requests: (requests.some((one) => one.id === id)
          ? requests.map((one) => (one.id === id ? own : one))
          : [...requests, own]
        ).slice(-MOST.requests),
      }));
    },
    async forget({ id }) {
      check(ID.test(id));
      return change(({ requests, ...kept }) => ({
        ...kept,
        requests: requests.filter((one) => one.id !== id),
      }));
    },
  };
  return async (action, data = {}) => {
    check(
      Object.hasOwn(FIELDS, action) &&
        isObject(data) &&
        Object.keys(data).every((name) => FIELDS[action].includes(name)),
    );
    return act[action](data);
  };
}
