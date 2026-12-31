// What the separate window lets through to Word, how much of it at once, and how a long text is
// read in parts.
import assert from 'node:assert/strict';
import test from 'node:test';
import { checkedSteps, readAll, runSteps } from '../offline/app/document-steps.mjs';
import { createOfficeSession } from '../offline/app/office-session.mjs';

const words = (at, was = 'Old text.', text = 'New') => ({
  ...{ do: 'words', at, was, edits: [{ from: 0, to: 3, text }] },
});
/** A step of every kind. */
const all = [
  words(1),
  {
    ...{ do: 'add', at: 1, side: 'after', was: '' },
    paragraphs: [
      {
        parts: [{ text: 'a', look: { bold: true, color: '#C00000' }, link: 'https://x.test/' }],
        ...{ style: { key: 'heading 1' }, item: { depth: 0, ordered: true }, look: { size: 11 } },
      },
      { parts: [], style: { name: 'My style' } },
    ],
  },
  { do: 'remove', at: 2, was: ['a', 'b'] },
  { do: 'move', at: 2, was: ['a'], to: 5, side: 'before', beside: 'x' },
  { do: 'dress', at: 3, was: 'a', item: null },
  {
    ...{ do: 'dress', at: 3, was: 'a', style: { key: 'quote' } },
    ...{ item: { depth: 1, ordered: false, first: true }, part: { from: 0, to: 1 } },
    look: { italic: true, highlight: 'none', align: 'justify', first: -18, line: 1.5 },
  },
  { do: 'addTable', at: 1, side: 'before', was: 'a', rows: [['a', 'b']] },
  { do: 'removeTable', table: 1 },
  { do: 'addRows', table: 1, at: 1, side: 'after', rows: [['a']] },
  { do: 'removeRows', table: 1, at: 1, count: 2 },
  { do: 'addColumn', table: 1, at: 1, side: 'after', cells: ['a'] },
  { do: 'removeColumn', table: 1, at: 1 },
  { do: 'comment', at: 1, was: 'a', part: { from: 0, to: 1 }, text: 'Why?' },
  { do: 'uncomment', id: '3' },
  { do: 'reply', id: '3', text: 'Because.' },
  { do: 'resolve', id: '3', on: true },
  { do: 'tracked', at: 1, count: 0 },
  {
    ...{ do: 'settle', at: 1, count: 1, how: 'reject' },
    keep: [{ kind: 'added', text: 'a', author: 'Ben' }],
  },
  { do: 'select', at: 1, to: 2 },
];

test('steps of every kind go through as they are, without anything unknown in them', () => {
  assert.deepEqual(checkedSteps(all), all);
  assert.deepEqual(checkedSteps([{ ...words(1), extra: 'x' }]), [words(1)]);
});

test('nothing else gets to Word', () => {
  const wrong = [
    null,
    { do: 'run', script: 'x' },
    { ...words(1), at: 0 },
    { ...words(1), at: '1' },
    { ...words(1), was: undefined },
    { ...words(1), edits: [{ from: 3, to: 1, text: '' }] },
    { ...words(1), edits: [{ from: 0, to: 99, text: '' }] },
    { ...words(1), edits: [{ from: 0, to: 1, text: 'a\u0007b' }] },
    { ...all[1], paragraphs: [] },
    {
      ...all[1],
      paragraphs: [{ parts: [{ text: 'a', link: 'file:///x' }], style: { key: 'normal' } }],
    },
    { ...all[1], paragraphs: [{ parts: [{ text: 'a' }], style: { key: 'mine' } }] },
    { ...all[1], paragraphs: [{ parts: [{ text: 'a' }], style: { name: '' } }] },
    { ...all[4], look: { color: 'red' } },
    { ...all[4], look: { size: 5000 } },
    { ...all[4], look: { macro: 1 } },
    { ...all[6], rows: [['a', 'b'], ['c']] },
    { ...all[9], count: 0 },
    { ...all[17], how: 'delete' },
    { ...all[18], to: 0 },
  ];
  for (const step of wrong)
    assert.throws(() => checkedSteps([step]), /改动无效/, JSON.stringify(step) ?? 'null');
  assert.throws(() => checkedSteps('x'), /改动无效/);
});

test('steps that one helper has no time for go on with the next', async () => {
  const asked = [];
  const office = async (op, { guard, steps, track }) => {
    asked.push(steps.length);
    assert.deepEqual([op, guard, track], ['documentRun', 'A', true]);
    // It says how far it came.
    return { replies: steps.slice(0, 2).map(() => ({})), failed: null };
  };
  const steps = [1, 2, 3, 4, 5].map((at) => words(at));
  assert.deepEqual(await runSteps(office, 'A', steps, true), { replies: [{}, {}, {}, {}, {}] });
  assert.deepEqual(asked, [5, 3, 1]);
});

test('what failed says how far it is, also when a helper is lost on the way', async () => {
  const steps = [1, 2, 3].map((at) => words(at));
  const refusing = async () => ({ replies: [{}], failed: '这段文字已经变了，没有改动。' });
  assert.deepEqual(await runSteps(refusing, 'A', steps, false), {
    replies: [{}],
    failed: '这段文字已经变了，没有改动。',
  });
  let calls = 0;
  const lost = async () => {
    if (calls++) throw Error('Office 未响应。');
    return { replies: [{}, {}], failed: null };
  };
  assert.deepEqual(await runSteps(lost, 'A', steps, false), {
    replies: [{}, {}],
    failed: 'Office 未响应。',
  });
  await assert.rejects(
    runSteps(async () => Promise.reject(Error('Office 未响应。')), 'A', steps, false),
    /未响应/,
  );
  // One that does nothing and says nothing would be asked for ever.
  assert.deepEqual(await runSteps(async () => ({ replies: [], failed: null }), 'A', steps, false), {
    replies: [],
    failed: 'Word 没有完成这项操作。',
  });
});

test('a long text is read in parts, of the same document', async () => {
  const texts = ['a', 'b', 'c', 'd', 'e'];
  const office =
    (guards) =>
    async (op, { from = 0 }) => {
      assert.equal(op, 'document');
      const some = texts.slice(from, from + 2);
      const next = from + some.length;
      return {
        ...{ guard: guards.shift() ?? 'A', open: ['A'], next: next < texts.length ? next : null },
        info: {
          ...{
            name: 'A.docx',
            tracked: 0,
            selected: null,
            paragraphs: some.map((text) => ({ text })),
          },
          ...(from ? {} : { tables: [], comments: [] }),
        },
      };
    };
  const read = await readAll(office([]));
  assert.deepEqual(
    read.info.paragraphs.map(({ text }) => text),
    texts,
  );
  assert.deepEqual([read.guard, read.info.name, read.info.tables], ['A', 'A.docx', []]);
  // Another document came to the front meanwhile.
  await assert.rejects(readAll(office(['A', 'B'])), /当前是另一个文档/);
});

test('the window knows documents by ids of their own, and one that was saved anew as the same', async () => {
  const calls = [];
  const state = { guard: ['A.docx', 'Disk:A.docx'], texts: ['One.', 'Two.', 'Three.'] };
  const session = createOfficeSession('word', '/nowhere', {
    run: async (_root, request) => {
      calls.push(request);
      const { op, guard } = request;
      if (op === 'document')
        return {
          ...{ guard: state.guard, open: [state.guard], next: null },
          info: {
            ...{ name: state.guard[0], tracked: 0, tracking: false, locked: null, selected: null },
            ...{
              tables: [],
              comments: [],
              paragraphs: state.texts.map((text) => ({ text, key: null })),
            },
          },
        };
      assert.equal(op, 'documentRun');
      if (JSON.stringify(guard) !== JSON.stringify(state.guard))
        throw Error('当前是另一个文档，没有改动。');
      return { replies: request.steps.map(() => ({ id: null })), failed: null };
    },
  });
  const read = async () => {
    const { ok, value } = await session.invoke('document', {});
    assert.equal(ok, true);
    return value;
  };
  const first = await read();
  assert.deepEqual(first.paragraphs[0], { text: 'One.' });
  assert.equal('selected' in first, false);
  const run = (id, steps = [words(1)], track = true) =>
    session.invoke('documentRun', { id, steps, track });
  assert.deepEqual((await run(first.id)).value, { replies: [{}] });
  assert.deepEqual(calls.at(-1), {
    ...{ host: 'word', op: 'documentRun', guard: state.guard, steps: [words(1)], track: true },
  });
  // Saved under another name it is still the same one.
  state.guard = ['B.docx', 'Disk:B.docx'];
  state.texts.push('Four.');
  assert.equal((await read()).id, first.id);
  assert.equal((await run(first.id)).ok, true);
  // Another one has another id, and nothing is done to it by mistake.
  state.guard = ['C.docx', 'Disk:C.docx'];
  state.texts = ['Else.'];
  const other = await read();
  assert.notEqual(other.id, first.id);
  assert.equal((await run(first.id)).ok, false);
  assert.equal((await run('unknown')).ok, false);
  assert.equal((await run(other.id, [{ do: 'run' }])).ok, false);
});
