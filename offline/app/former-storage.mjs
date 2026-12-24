import { readFile, readdir, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { join } from 'node:path';

// Up to v0.18.2 the window was Electron's, and the page's own settings are in Chromium's Local
// Storage: a LevelDB, read here without changing it. Its files are logs, which hold the latest
// writes, and sorted tables. Every entry carries a sequence number, and the highest one counts,
// so the files can be read in any order.
const KEYS = [
  'triobridge.presentation.saved-themes.v1',
  'triobridge.presentation.template-theme.v1',
  'triobridge.ppt.recipes.v1',
  'triobridge.ui-language.v1',
];
const PAGE = Buffer.from('_file://\0', 'latin1');
const LARGEST = 40_000_000;

function formerDirectory() {
  const data =
    process.platform === 'darwin'
      ? join(homedir(), 'Library/Application Support')
      : process.env.APPDATA;
  return data && join(data, 'TrioBridge AI', 'Local Storage', 'leveldb');
}

/** Reads numbers of LevelDB's variable length, and the bytes they announce. */
function reader(bytes, at = 0) {
  const varint = () => {
    let value = 0;
    for (let scale = 1; ; scale *= 128) {
      const byte = bytes[at++];
      if (byte === undefined) throw Error('The file ends too early.');
      value += (byte & 127) * scale;
      if (byte < 128) return value;
    }
  };
  const take = (length) => {
    if (at + length > bytes.length) throw Error('The file ends too early.');
    return bytes.subarray(at, (at += length));
  };
  return { varint, take, done: (end = bytes.length) => at >= end };
}

/** One log record can be spread over several blocks of 32 KB. */
function* logRecords(file) {
  let parts = [];
  for (let block = 0; block < file.length; block += 32768) {
    const end = Math.min(block + 32768, file.length);
    for (let at = block; at + 7 <= end;) {
      const length = file.readUInt16LE(at + 4);
      const type = file[at + 6]; // 1 whole, 2 first, 3 middle, 4 last
      if (!type || at + 7 + length > end) break;
      if (type < 3) parts = [];
      parts.push(file.subarray(at + 7, at + 7 + length));
      if (type === 1 || type === 4) yield Buffer.concat(parts);
      at += 7 + length;
    }
  }
}
function* logEntries(file) {
  for (const record of logRecords(file)) {
    let sequence = Number(record.readBigUInt64LE(0));
    const read = reader(record, 12);
    for (let left = record.readUInt32LE(8); left; left--) {
      const removed = read.take(1)[0] === 0;
      const key = read.take(read.varint());
      yield { key, sequence: sequence++, value: removed ? undefined : read.take(read.varint()) };
    }
  }
}

function unsnappy(bytes) {
  const read = reader(bytes);
  const size = read.varint();
  if (size > LARGEST) throw Error('The block is too large.');
  const out = Buffer.alloc(size);
  let at = 0;
  while (!read.done()) {
    const tag = read.take(1)[0];
    const kind = tag & 3;
    let length = tag >> 2;
    if (!kind) {
      if (length > 59) length = read.take(length - 59).reduceRight((n, byte) => n * 256 + byte, 0);
      at += read.take(length + 1).copy(out, at);
      continue;
    }
    let offset;
    if (kind === 1) {
      offset = ((tag >> 5) << 8) | read.take(1)[0];
      length = (length & 7) + 4;
    } else {
      offset = read.take(kind === 2 ? 2 : 4).reduceRight((n, byte) => n * 256 + byte, 0);
      length += 1;
    }
    if (!offset || offset > at || at + length > size) throw Error('The block is damaged.');
    // A copy may run into what it has just written, so byte by byte.
    for (; length; length--, at++) out[at] = out[at - offset];
  }
  return out;
}
function* blockEntries(file, handle) {
  const read = reader(handle);
  const [offset, size] = [read.varint(), read.varint()];
  const kind = file[offset + size];
  if (kind > 1) throw Error('The block is compressed in an unknown way.');
  const stored = file.subarray(offset, offset + size);
  const block = kind ? unsnappy(stored) : stored;
  const end = block.length - 4 - 4 * block.readUInt32LE(block.length - 4);
  const entries = reader(block);
  let key = Buffer.alloc(0);
  while (!entries.done(end)) {
    const [shared, added, length] = [entries.varint(), entries.varint(), entries.varint()];
    key = Buffer.concat([key.subarray(0, shared), entries.take(added)]);
    yield { key, value: entries.take(length) };
  }
}
function* tableEntries(file) {
  const footer = file.subarray(-48);
  if (footer.readBigUInt64LE(40) !== 0xdb4775248b80fb57n) throw Error('Not a LevelDB table.');
  for (const block of blockEntries(file, footer.subarray(secondHandle(footer))))
    for (const { key, value } of blockEntries(file, block.value)) {
      const mark = key.readBigUInt64LE(key.length - 8);
      yield {
        key: key.subarray(0, -8),
        sequence: Number(mark >> 8n),
        value: mark & 255n ? value : undefined,
      };
    }
}
/** Where the footer's second handle starts, after the two numbers of the first. */
function secondHandle(footer) {
  let at = 0;
  for (let numbers = 2; numbers; at++) if (footer[at] < 128) numbers--;
  return at;
}

/** Chromium writes a text as one byte a character when it can, and marks which. */
const text = (bytes) => bytes.toString(bytes[0] ? 'latin1' : 'utf16le', 1);

/** What the Electron window's page had saved, by key; nothing when there was no such window. */
export async function formerStorage(directory = formerDirectory()) {
  const latest = new Map();
  try {
    for (const name of await readdir(directory)) {
      const entries = { log: logEntries, ldb: tableEntries }[name.split('.')[1]];
      const file = join(directory, name);
      if (!entries || (await stat(file)).size > LARGEST) continue;
      try {
        for (const { key, sequence, value } of entries(await readFile(file))) {
          if (!key.subarray(0, PAGE.length).equals(PAGE)) continue;
          const name = text(key.subarray(PAGE.length));
          if (KEYS.includes(name) && sequence >= (latest.get(name)?.sequence ?? 0))
            latest.set(name, { sequence, value: value && text(value) });
        }
      } catch {
        // A file cut short still gave what came before the cut.
      }
    }
  } catch {
    return {};
  }
  return Object.fromEntries(
    [...latest].flatMap(([key, { value }]) => (value === undefined ? [] : [[key, value]])),
  );
}

/** The first thing the new window's page runs: it puts back, once, what isn't there yet. */
export function restoring(saved) {
  return `(() => {
  const moved = 'triobridge.moved.v1';
  if (window !== window.top || localStorage.getItem(moved)) return;
  for (const [key, value] of Object.entries(${JSON.stringify(saved)}))
    if (localStorage.getItem(key) === null) localStorage.setItem(key, value);
  localStorage.setItem(moved, '1');
})();`;
}
