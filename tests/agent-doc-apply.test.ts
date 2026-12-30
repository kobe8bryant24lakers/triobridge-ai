import { describe, expect, it } from 'vitest';
import { applyChanges, accept, numbersSince, takeBack, type Round } from '../src/agent/doc/apply';
import { readDocument } from '../src/agent/doc/read';
import { resolveChanges } from '../src/agent/doc/changes';
import type { Given, MemoryDocument } from '../src/document/memory';
import type { DocumentAccess } from '../src/document/types';
import { carry, documentWith, textsOf } from './helpers/document';

const given: Given[] = [
  '# 1. Goals',
  'We will open two shops.',
  '- North',
  '- South',
  '# 2. Budget',
  'It is small.',
  [
    ['Item', 'Cost'],
    ['Rent', '10'],
    ['Staff', '20'],
  ],
  '# 3. Risks',
  { text: 'Rain.', look: { color: '#7F7F7F' } },
  '# 4. End',
];
const plan = (options = {}) => documentWith(given, options);
/** All there is to a document but its name, to hold one state against another. */
const stateOf = (doc: MemoryDocument) => {
  const { id: _, selected: __, ...info } = doc.info();
  return info;
};
async function make(
  doc: MemoryDocument,
  operations: object[],
  { track = true, access = doc as DocumentAccess } = {},
): Promise<{ rounds: Round[]; applied: Awaited<ReturnType<typeof applyChanges>> }> {
  const read = await readDocument(doc);
  const resolved = resolveChanges(operations, read, { track });
  if (resolved.refused.length) throw new Error(resolved.refused.join('\n'));
  const applied = await applyChanges(access, resolved.changes, read, {
    track,
    again: (ops, now, numbers) =>
      resolveChanges(
        operations.map((one, i) => (ops.has(i) ? one : undefined)),
        now,
        { numbers, track },
      ).changes,
  });
  return { rounds: applied.rounds, applied };
}
const everything = [
  { op: 'edit', p: 2, find: 'two', with: 'three' },
  { op: 'style', p: 6, style: 'Quote' },
  { op: 'insert', after: 2, text: 'More text.\n\n- East' },
  { op: 'delete', p: 4 },
  { op: 'move', section: 13, before: 5 },
  { op: 'format', on: 'North', bold: true },
  { op: 'cells', table: 1, row: 2, column: 'Cost', text: '12' },
  { op: 'rows', table: 1, after: 2, rows: [['Power', '5']] },
  { op: 'comment', p: 6, text: 'Sure?' },
];

describe('changes to a document', () => {
  for (const track of [true, false]) {
    const how = track ? 'tracked' : 'not tracked';
    it(`are made and taken back as if nothing had been, ${how}`, async () => {
      const doc = plan();
      const before = stateOf(doc);
      const { rounds, applied } = await make(doc, everything, { track });
      expect(applied.refused).toEqual([]);
      expect(textsOf(doc)).toEqual([
        ...['1. Goals', 'We will open three shops.', 'More text.', 'East', 'North'],
        ...['2. Risks', 'Rain.', '3. Budget', 'It is small.'],
        ...['Item', 'Cost', 'Rent', '12', 'Power', '5', 'Staff', '20', '4. End'],
      ]);
      expect(doc.info().tracked > 0).toBe(track);
      const { left, stays } = await takeBack(doc, doc.info().id, rounds);
      expect([left, stays]).toEqual([0, []]);
      expect(stateOf(doc)).toEqual(before);
    });

    it(`leaves alone what was changed since, ${how}`, async () => {
      const doc = plan();
      const { rounds } = await make(
        doc,
        [
          { op: 'edit', p: 2, find: 'two', with: 'three' },
          { op: 'edit', p: 6, find: 'small', with: 'large' },
          { op: 'insert', after: 6, text: 'New one.\n\nAnother one.' },
          { op: 'delete', p: 3 },
        ],
        { track },
      );
      // The person goes on: a paragraph above, one of ours, and one of theirs.
      const texts = textsOf(doc);
      const paragraph = (text: string) => ({
        parts: [{ text }],
        style: { key: 'normal' as const },
      });
      await carry(
        doc,
        [
          { do: 'add', at: 1, side: 'before', was: texts[0], paragraphs: [paragraph('Top.')] },
          { do: 'words', at: 6, was: 'It is large.', edits: [{ from: 0, to: 2, text: 'That' }] },
          { do: 'words', at: 8, was: 'Another one.', edits: [{ from: 0, to: 7, text: 'My' }] },
          { do: 'words', at: 16, was: 'Rain.', edits: [{ from: 0, to: 4, text: 'Snow' }] },
        ],
        false,
      );
      const { left } = await takeBack(doc, doc.info().id, rounds);
      expect(left).toBe(2);
      expect(textsOf(doc).filter((text) => !/^\d+$/.test(text))).toEqual([
        ...['Top.', '1. Goals', 'We will open two shops.', 'North', 'South', '2. Budget'],
        ...[
          'That is large.',
          'My one.',
          'Item',
          'Cost',
          'Rent',
          'Staff',
          '3. Risks',
          'Snow.',
          '4. End',
        ],
      ]);
    });
  }

  it('are taken back after they were accepted in Word, too', async () => {
    const doc = plan();
    const before = stateOf(doc);
    const { rounds } = await make(doc, everything.slice(0, 7));
    const count = textsOf(doc).length;
    await carry(doc, [
      { do: 'settle', at: count + 1, count: 0, how: 'accept' },
      { do: 'settle', at: 1, count, how: 'accept' },
      { do: 'settle', at: 1, count: 0, how: 'accept' },
    ]);
    expect(doc.info().tracked).toBe(0);
    await takeBack(doc, doc.info().id, rounds);
    expect(stateOf(doc)).toEqual(before);
  });

  it('are accepted with one click, and only they', async () => {
    const doc = plan({ author: 'Ben' });
    await carry(doc, [
      {
        do: 'words',
        at: 2,
        was: 'We will open two shops.',
        edits: [{ from: 0, to: 2, text: 'They' }],
      },
      { do: 'words', at: 6, was: 'It is small.', edits: [{ from: 6, to: 11, text: 'tiny' }] },
    ]);
    const { rounds } = await make(doc, [
      { op: 'edit', p: 2, find: 'two', with: 'three' },
      { op: 'delete', p: 4 },
      { op: 'insert', after: 1, text: 'New.' },
    ]);
    await accept(doc, doc.info().id, rounds);
    expect(doc.markup(3)).toBe('[-We-][+They+] will open three shops.');
    expect(doc.info().tracked).toBe(4);
    expect(textsOf(doc).slice(0, 5)).toEqual([
      '1. Goals',
      'New.',
      'They will open three shops.',
      'North',
      '2. Budget',
    ]);
  });

  it('keep what others had tracked before when they are taken back', async () => {
    const doc = plan({ author: 'Ben' });
    const was = 'We will open two shops.';
    await carry(doc, [{ do: 'words', at: 2, was, edits: [{ from: 0, to: 2, text: 'They' }] }]);
    const before = stateOf(doc);
    const { rounds } = await make(doc, [
      { op: 'edit', p: 2, find: 'two', with: 'three' },
      { op: 'delete', p: 3 },
    ]);
    await takeBack(doc, doc.info().id, rounds);
    expect(stateOf(doc)).toEqual(before);
    expect(doc.markup(2)).toBe('[-We-][+They+] will open two shops.');
  });

  it('go on after one that Word refuses, and say which it was', async () => {
    const doc = documentWith([
      { parts: [{ text: 'Sales grew' }, { text: '\u0002', object: true }, { text: ' in May.' }] },
      'Second.',
      'Third.',
    ]);
    const { applied } = await make(doc, [
      { op: 'edit', p: 2, find: 'Second', with: 'Two' },
      { op: 'delete', p: 1 },
      { op: 'edit', p: 3, find: 'Third', with: 'Three' },
    ]);
    expect(applied.refused).toEqual([]);
    const other = documentWith([
      { parts: [{ text: 'Sales grew' }, { text: '\u0002', object: true }, { text: ' in May.' }] },
      'Second.',
    ]);
    const { applied: some } = await make(other, [
      { op: 'rewrite', p: 1, text: 'Costs fell.' },
      { op: 'edit', p: 2, find: 'Second', with: 'Two' },
    ]);
    expect(some.refused.map(({ change, why }) => [change.op, why])).toEqual([
      [0, '这些文字中间有脚注、图片或域，没有改动。'],
    ]);
    expect(textsOf(other)).toEqual(['Sales grew\u0002 in May.', 'Two.']);
    expect(some.done.map(({ op }) => op)).toEqual([1]);
  });

  it('try the smallest differences where something stands between the words', async () => {
    const doc = documentWith([
      {
        parts: [
          { text: 'Due to the fact that it rained' },
          { text: '\u0002', object: true },
          { text: ', the event was not held.' },
        ],
      },
    ]);
    const { applied } = await make(doc, [
      { op: 'rewrite', p: 1, text: 'Because it rained\u0002, the event was called off.' },
    ]);
    expect(applied.refused).toEqual([]);
    expect(textsOf(doc)).toEqual(['Because it rained\u0002, the event was called off.']);
  });

  it('stop where the person stops them, and can be taken back until there', async () => {
    const doc = documentWith(Array.from({ length: 90 }, (_, i) => `Text ${i}.`));
    const before = stateOf(doc);
    const stop = new AbortController();
    const read = await readDocument(doc);
    const operations = read.info.paragraphs.map((_, i) => ({
      op: 'edit',
      p: i + 1,
      find: 'Text',
      with: 'Line',
    }));
    const { changes } = resolveChanges(operations, read);
    const applied = await applyChanges(doc, changes, read, {
      track: true,
      signal: stop.signal,
      progress: (done) => done > 30 && stop.abort(),
    });
    expect(applied.stopped).toBe(true);
    expect(applied.done.length).toBeGreaterThan(30);
    expect(applied.done.length).toBeLessThan(90);
    await takeBack(doc, doc.info().id, applied.rounds);
    expect(stateOf(doc)).toEqual(before);
  });

  it('find paragraphs again that moved while the model was thinking', async () => {
    const doc = plan();
    const read = await readDocument(doc);
    await carry(
      doc,
      [
        {
          ...{ do: 'add', at: 1, side: 'before', was: '1. Goals' },
          paragraphs: [{ parts: [{ text: 'Top.' }], style: { key: 'normal' } }],
        },
        { do: 'words', at: 7, was: 'It is small.', edits: [{ from: 0, to: 2, text: 'That' }] },
      ],
      false,
    );
    const now = await readDocument(doc);
    const { numbers, same } = numbersSince(read, now);
    expect(same).toBe(false);
    expect([numbers.get(2), numbers.get(6), numbers.get(14)]).toEqual([3, undefined, 15]);
    const { changes, refused } = resolveChanges(
      [
        { op: 'edit', p: 2, find: 'two', with: 'three' },
        { op: 'rewrite', p: 6, text: 'It is large.' },
      ],
      now,
      { numbers },
    );
    expect(refused).toEqual(['2 rewrite: ¶6 has changed or gone in the meantime.']);
    expect(changes[0].steps).toMatchObject([{ at: 3 }]);
    expect(numbersSince(now, now).same).toBe(true);
  });
});
