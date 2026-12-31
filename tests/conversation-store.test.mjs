import { afterEach, beforeEach, test } from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm, stat, utimes, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  conversationsDirectory,
  createConversationStore,
  placeOf,
} from '../scripts/conversation-store.mjs';

const DAY = 24 * 60 * 60 * 1000;
const START = Date.UTC(2026, 11, 31, 9);
const REPORT = { name: 'Report.docx', place: '/Users/ann/Report.docx' };

let folder, clock;
beforeEach(async () => {
  folder = join(await mkdtemp(join(tmpdir(), 'triobridge-kept-')), 'conversations');
  clock = START;
});
afterEach(() => rm(join(folder, '..'), { recursive: true, force: true }));
const store = (more = {}) =>
  createConversationStore({ directory: folder, now: () => clock, ...more });
const turn = (words, more = {}) => ({ id: randomUUID(), at: clock, words, ...more });
const about = (id, file = REPORT, more = {}) => ({ id, host: 'word', file, ...more });

test('a conversation is kept with its file, and comes back in the order it was held', async () => {
  const kept = store();
  const id = randomUUID();
  const [first, second] = [turn('Proofread this\nand keep my wording.'), turn('Shorter')];
  second.at += 60_000;
  assert.deepEqual(await kept('write', { ...about(id), turn: second }), { kept: true });
  clock += 60_000;
  await kept('write', { ...about(id), turn: first });
  const { on, conversations } = await kept('list', { host: 'word', file: REPORT });
  assert.equal(on, true);
  assert.deepEqual(conversations, [
    {
      ...{ id, name: 'Report.docx', here: true, began: START, used: clock, count: 2 },
      title: 'Proofread this and keep my wording.',
    },
  ]);
  const read = await kept('read', { id });
  assert.deepEqual(read.turns, [first, second]);
  assert.deepEqual([read.id, read.host, read.name], [id, 'word', 'Report.docx']);
  assert.equal(await kept('read', { id: randomUUID() }), null);
});

test('a request that is written again takes its own place', async () => {
  const kept = store();
  const id = randomUUID();
  const own = turn('Add a summary');
  await kept('write', { ...about(id), turn: { ...own, say: '' } });
  await kept('write', { ...about(id), turn: { ...own, say: 'Done.', undone: 'Undone.' } });
  const { turns } = await kept('read', { id });
  assert.deepEqual(turns, [{ ...own, say: 'Done.', undone: 'Undone.' }]);
});

test('a window and a pane can go on with one conversation at the same time', async () => {
  const [one, other] = [store(), store()];
  const id = randomUUID();
  const all = Array.from({ length: 24 }, (_, i) => ({ ...turn(`Request ${i}`), at: START + i }));
  await Promise.all(
    all.map((own, i) => (i % 2 ? one : other)('write', { ...about(id), turn: own })),
  );
  const { turns } = await one('read', { id });
  assert.deepEqual(
    turns.map(({ words }) => words),
    all.map(({ words }) => words),
  );
});

test('only the conversations of the app are listed, the last one first', async () => {
  const kept = store();
  const [word, sheet, later] = [randomUUID(), randomUUID(), randomUUID()];
  await kept('write', { ...about(word), turn: turn('One') });
  const book = { name: 'Shop.xlsx', place: 'C:\\Shop.xlsx' };
  await kept('write', { id: sheet, host: 'excel', file: book, turn: turn('Two') });
  clock += 1000;
  const other = { name: 'Letter.docx', place: '/Users/ann/Letter.docx' };
  await kept('write', { ...about(later, other), turn: turn('Three') });
  const { conversations } = await kept('list', { host: 'word', file: REPORT });
  assert.deepEqual(
    conversations.map(({ id, here }) => [id, here]),
    [
      [later, false],
      [word, true],
    ],
  );
});

test('a file is known by its place, however that is written', () => {
  const volumes = (name) => (name === 'Macintosh HD' ? '/' : `/Volumes/${name}`);
  const place = (raw) => placeOf(raw, volumes);
  const own = '/Users/ann/Q3 Bericht/Übersicht.docx';
  for (const raw of [
    own,
    own.normalize('NFD'),
    'file:///Users/ann/Q3%20Bericht/%C3%9Cbersicht.docx',
    'file://localhost/Users/ann/Q3%20Bericht/%C3%9Cbersicht.docx',
    'Macintosh HD:Users:ann:Q3 Bericht:Übersicht.docx',
  ])
    assert.equal(place(raw), own, raw);
  assert.equal(place('Stick:Report.docx'), '/Volumes/Stick/Report.docx');
  for (const raw of [
    'C:\\Users\\Ann\\Report.docx',
    'c:/users/ann/report.docx',
    'file:///C:/Users/Ann/Report.docx',
  ])
    assert.equal(place(raw), 'c:/users/ann/report.docx', raw);
  assert.equal(place('\\\\server\\share\\Report.docx'), '//server/share/report.docx');
  assert.equal(
    place('https://Example.sharepoint.com/sites/x/Shared%20Documents/Report.docx?web=1#a'),
    'https://example.sharepoint.com/sites/x/shared documents/report.docx',
  );
  // One that was never saved has no place.
  for (const raw of ['Document1', 'Presentation3', '', undefined, null, 7])
    assert.equal(place(raw), '', String(raw));
});

test('a document that was never saved is in the list, and nowhere the open file', async () => {
  const kept = store();
  const id = randomUUID();
  const unsaved = { name: 'Document1', place: 'Document1' };
  await kept('write', { ...about(id, unsaved), turn: turn('Write a letter') });
  const list = await kept('list', { host: 'word', file: unsaved });
  assert.deepEqual(
    list.conversations.map(({ name, here }) => [name, here]),
    [['Document1', false]],
  );
  // Once it is saved and used again, it belongs to its file.
  await kept('write', { ...about(id), turn: turn('Shorter') });
  const { conversations } = await kept('list', { host: 'word', file: REPORT });
  assert.deepEqual([conversations[0].name, conversations[0].here], ['Report.docx', true]);
});

test('it knows whether a conversation was held in the separate window', async () => {
  const kept = store();
  const id = randomUUID();
  await kept('write', { ...about(id), turn: turn('One') });
  assert.equal((await kept('list', { host: 'word' })).conversations[0].window, undefined);
  await kept('write', { ...about(id), window: true, turn: turn('Two') });
  await kept('write', { ...about(id), turn: turn('Three') });
  assert.equal((await kept('list', { host: 'word' })).conversations[0].window, true);
});

test('what is older than ninety days goes, and only the newest stay', async () => {
  const kept = store({ most: 3 });
  const ids = Array.from({ length: 5 }, () => randomUUID());
  for (const id of ids) {
    await kept('write', { ...about(id), turn: turn(id) });
    clock += 1000;
  }
  const listed = async () =>
    (await kept('list', { host: 'word' })).conversations.map(({ id }) => id);
  assert.deepEqual(await listed(), ids.slice(2).reverse());
  assert.equal((await readdir(folder)).filter((name) => name.endsWith('.jsonl')).length, 3);
  clock = START + 90 * DAY;
  assert.equal((await listed()).length, 3);
  clock += 5000;
  assert.deepEqual(await listed(), []);
});

test('keeping can be turned off, and what is there goes on request', async () => {
  const kept = store();
  const [one, two] = [randomUUID(), randomUUID()];
  await kept('write', { ...about(one), turn: turn('One') });
  await kept('write', { ...about(two), turn: turn('Two') });
  await kept('settings', { on: false });
  assert.deepEqual(await kept('write', { ...about(randomUUID()), turn: turn('Three') }), {
    kept: false,
  });
  // Nothing is added to one that is there either.
  await kept('write', { ...about(one), turn: turn('Four') });
  assert.equal((await kept('read', { id: one })).turns.length, 1);
  const list = await kept('list', { host: 'word' });
  assert.deepEqual([list.on, list.conversations.length], [false, 2]);
  await kept('delete', { id: one });
  assert.equal(await kept('read', { id: one }), null);
  await kept('delete', { all: true });
  assert.deepEqual((await kept('list', { host: 'word' })).conversations, []);
  assert.deepEqual(
    (await readdir(folder)).filter((name) => name.endsWith('.jsonl')),
    [],
  );
  // Turned on again, it is as before; another window sees the same.
  await kept('settings', { on: true, told: true });
  const { on, told } = await store()('list', { host: 'word' });
  assert.deepEqual([on, told], [true, true]);
});

test('requests can be saved for an app, changed, and let go', async () => {
  const kept = store();
  const [clean, sum] = [randomUUID(), randomUUID()];
  await kept('save', { request: { id: clean, host: 'excel', name: 'Tidy', words: 'Clean up.' } });
  clock += 1000;
  await kept('save', { request: { id: sum, host: 'excel', name: 'Sum', words: 'Sum up …' } });
  const names = async (host) =>
    (await kept('list', { host })).requests.map(({ name, words }) => [name, words]);
  assert.deepEqual(await names('excel'), [
    ['Tidy', 'Clean up.'],
    ['Sum', 'Sum up …'],
  ]);
  assert.deepEqual(await names('word'), []);
  // One that is changed keeps its place.
  await kept('save', { request: { id: clean, host: 'excel', name: 'Tidy up', words: 'Clean.' } });
  assert.deepEqual((await names('excel'))[0], ['Tidy up', 'Clean.']);
  await kept('forget', { id: clean });
  assert.deepEqual(await names('excel'), [['Sum', 'Sum up …']]);
  // Deleting all conversations leaves them: they were saved on purpose. So does turning it off.
  await kept('delete', { all: true });
  await kept('settings', { on: false });
  await kept('save', { request: { id: clean, host: 'excel', name: 'Tidy', words: 'Clean up.' } });
  assert.equal((await names('excel')).length, 2);
});

test('a damaged file or line is left out, and left where it is', async () => {
  const kept = store();
  const [good, bad] = [randomUUID(), randomUUID()];
  await kept('write', { ...about(good), turn: turn('One') });
  await kept('write', { ...about(good), turn: { ...turn('Two'), at: clock + 1 } });
  const file = join(folder, `${good}.jsonl`);
  const [head, one, two] = (await readFile(file, 'utf8')).trimEnd().split('\n');
  await writeFile(file, [head, one.slice(0, 20), two, ''].join('\n'));
  await writeFile(join(folder, `${bad}.jsonl`), '{"id":');
  await writeFile(join(folder, 'notes.txt'), 'not ours');
  const { conversations } = await kept('list', { host: 'word' });
  assert.deepEqual(
    conversations.map(({ id }) => id),
    [good],
  );
  assert.deepEqual(
    (await kept('read', { id: good })).turns.map(({ words }) => words),
    ['Two'],
  );
  assert.equal(await kept('read', { id: bad }), null);
  assert.ok((await readdir(folder)).includes('notes.txt'));
  // Settings that can't be read are those of a new installation.
  await writeFile(join(folder, 'settings.json'), 'no');
  assert.equal((await kept('list', { host: 'word' })).on, true);
});

test('it only takes what it knows', async () => {
  const kept = store();
  const good = about(randomUUID());
  for (const [action, data] of [
    ['constructor', {}],
    ['list', { host: 'outlook' }],
    ['list', { host: 'word', more: 1 }],
    ['read', { id: '../../models/profiles' }],
    ['delete', { id: '../x' }],
    ['delete', {}],
    ['write', { ...good, turn: { ...turn('One'), id: 'x' } }],
    ['write', { ...good, turn: { ...turn('One'), at: 'now' } }],
    ['write', { ...good, turn: turn(7) }],
    ['write', { ...good, turn: turn('One', { say: 'x'.repeat(300_000) }) }],
    ['write', { ...good, id: 'x', turn: turn('One') }],
    ['write', { ...good, file: { name: 7 }, turn: turn('One') }],
    ['settings', { on: 'yes' }],
    ['save', { request: { id: randomUUID(), host: 'word', name: 'x', words: '' } }],
    ['save', { request: { id: randomUUID(), host: 'word', name: 'x', words: 'x'.repeat(5000) } }],
    ['save', { request: { id: 'x', host: 'word', name: 'x', words: 'x' } }],
  ])
    await assert.rejects(
      kept(action, data),
      /请求/,
      `${action} ${JSON.stringify(data).slice(0, 80)}`,
    );
  assert.deepEqual((await kept('list', { host: 'word' })).conversations, []);
});

test(
  'nobody else on this computer can read it',
  { skip: process.platform === 'win32' },
  async () => {
    const kept = store();
    const id = randomUUID();
    await kept('write', { ...about(id), turn: turn('One') });
    await kept('settings', { on: true });
    const mode = async (path) => (await stat(path)).mode & 0o777;
    assert.equal(await mode(folder), 0o700);
    assert.equal(await mode(join(folder, `${id}.jsonl`)), 0o600);
    assert.equal(await mode(join(folder, 'settings.json')), 0o600);
    assert.deepEqual(
      (await readdir(folder)).filter((name) => /tmp|lock/.test(name)),
      [],
    );
  },
);

test('a lock that a program left behind is out of the way soon', async () => {
  const kept = store();
  await kept('list', { host: 'word' });
  const lock = join(folder, '.lock');
  await writeFile(lock, '');
  const before = new Date(Date.now() - 20_000);
  await utimes(lock, before, before);
  const id = randomUUID();
  await kept('write', { ...about(id), turn: turn('One') });
  assert.equal((await kept('read', { id })).turns.length, 1);
});

test('what a program that died left half written goes, too', async () => {
  const kept = store();
  await kept('write', { ...about(randomUUID()), turn: turn('One') });
  const left = join(folder, `.${randomUUID()}.tmp`);
  const listed = async () => (await kept('list', { host: 'word' })).conversations.length;
  await writeFile(left, 'words of a document');
  // Another program may be writing it right now.
  assert.equal(await listed(), 1);
  assert.equal((await stat(left)).isFile(), true);
  await utimes(left, new Date(Date.now() - 60_000), new Date(Date.now() - 60_000));
  assert.equal(await listed(), 1);
  await assert.rejects(stat(left), { code: 'ENOENT' });
  // Nobody else writes while everything is deleted.
  await writeFile(left, 'words of a document');
  await kept('delete', { all: true });
  assert.deepEqual(
    (await readdir(folder)).filter((name) => /jsonl|tmp/.test(name)),
    [],
  );
});

test('the folder is beside the one of the models', () => {
  assert.match(
    conversationsDirectory('darwin'),
    /Library\/Application Support\/TrioBridge AI\/conversations$/,
  );
});
