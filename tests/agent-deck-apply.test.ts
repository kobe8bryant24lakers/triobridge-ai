import { describe, expect, it, vi } from 'vitest';
import { createDeckEditor } from '../src/agent/deck/apply';
import { resolveChanges } from '../src/agent/deck/changes';
import { readDeck } from '../src/agent/deck/map';
import { deckOf, shape, title } from './helpers/deck';
import { fakeDeck } from './helpers/deck-access';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: async () => 'base64',
}));

const NONE = { materials: [], includeImages: false };
const CAN = { insert: true, remove: true, reorder: true, backgrounds: true };
const start = () =>
  fakeDeck(
    deckOf([
      [title('One'), shape('3', { text: 'Revenue rose' })],
      [title('Two'), shape('3', { text: 'Costs fell' })],
      [title('Three'), shape('3', { text: 'Open a store' })],
    ]),
  );
async function make(deck: ReturnType<typeof fakeDeck>, ops: unknown[]) {
  const editor = createDeckEditor(deck);
  const read = await readDeck(deck);
  const { changes, refused } = resolveChanges(ops, read, { context: NONE, can: CAN });
  expect(refused).toEqual([]);
  return { editor, changes, applied: await editor.apply(read, changes) };
}
const texts = (deck: ReturnType<typeof fakeDeck>) =>
  deck.now.slides.map(({ shapes }) => shapes.map(({ text }) => text).join(' | '));
const risks = { title: 'Risks', layout: 'process', steps: [{ title: 'Rent', detail: 'May rise' }] };

describe('doing and undoing', () => {
  it('makes edits in one go, and brings the old values back', async () => {
    const deck = start();
    const before = structuredClone(deck.now);
    const { editor, applied } = await make(deck, [
      { op: 'set', slide: 1, object: '3', text: 'Revenue rose 12%', size: 24, x: 60 },
      { op: 'style', slides: 'all', role: 'title', color: '#2447A8' },
      { op: 'background', slides: [2], fill: { kind: 'solid', color: '#FAFBFE' } },
    ]);
    expect(deck.log).toEqual(['edit 4']);
    expect(applied.read.snapshot.slides[0].shapes[1].text).toBe('Revenue rose 12%');
    expect(await editor.undo(applied.undo)).toEqual({ left: 0 });
    expect(deck.now.slides).toEqual(before.slides);
  });

  it('undo leaves alone what the person has changed since', async () => {
    const deck = start();
    const { editor, applied } = await make(deck, [
      { op: 'set', slide: 1, object: '3', text: 'Shorter' },
      { op: 'set', slide: 2, object: '3', text: 'Shorter too' },
    ]);
    deck.now.slides[0].shapes[1].text = 'Shorter, and mine';
    expect(await editor.undo(applied.undo)).toEqual({ left: 1 });
    expect(texts(deck).slice(0, 2)).toEqual(['One | Shorter, and mine', 'Two | Costs fell']);
  });

  it('puts new slides where they belong, and takes them out again', async () => {
    const deck = start();
    const { editor, applied, changes } = await make(deck, [
      { op: 'add', after: 1, as: [risks, { ...risks, title: 'More risks' }] },
      { op: 'add', after: 0, as: [risks] },
    ]);
    expect(deck.log).toEqual(['insert 2 after s1', 'insert 1 first']);
    expect(deck.now.slideIds).toEqual(['new-3', 's1', 'new-1', 'new-2', 's2', 's3']);
    expect(applied.made[changes[0].id]).toEqual(['new-1', 'new-2']);
    await editor.undo(applied.undo);
    expect(deck.now.slideIds).toEqual(['s1', 's2', 's3']);
  });

  it('can take back a new slide whose old one PowerPoint wouldn’t give up', async () => {
    const deck = start();
    const remove = deck.remove!;
    deck.remove = async (ids, read) => {
      if (ids.includes('s2')) throw new Error('No copy of slide 2 could be kept.');
      return remove(ids, read);
    };
    const { editor, applied } = await make(deck, [
      { op: 'rebuild', slides: [2], as: [{ ...risks, notes: 'Costs fell' }] },
    ]);
    expect(applied.failed).toEqual(new Error('No copy of slide 2 could be kept.'));
    expect(deck.now.slideIds).toEqual(['s1', 's2', 'new-1', 's3']);
    await editor.undo(applied.undo);
    expect(deck.now.slideIds).toEqual(['s1', 's2', 's3']);
  });

  it('a slide made again takes the old one’s place, and undo brings that back', async () => {
    const deck = start();
    const { editor, applied } = await make(deck, [
      { op: 'rebuild', slides: [2], as: [{ ...risks, notes: 'Costs fell' }] },
    ]);
    expect(deck.log).toEqual(['insert 1 after s2', 'remove s2']);
    expect(deck.now.slideIds).toEqual(['s1', 'new-1', 's3']);
    await editor.undo(applied.undo);
    expect(texts(deck)[1]).toBe('Two | Costs fell');
    expect(deck.now.slides).toHaveLength(3);
  });

  it('moves and deletes, and undoes both in the right order', async () => {
    const deck = start();
    const { editor, applied } = await make(deck, [
      { op: 'delete', slides: [1] },
      { op: 'move', slides: [3], after: 0 },
    ]);
    expect(texts(deck).map((one) => one.slice(0, 5))).toEqual(['Three', 'Two |']);
    await editor.undo(applied.undo);
    expect(texts(deck).map((one) => one.split(' ')[0])).toEqual(['One', 'Two', 'Three']);
  });

  it('undoes turn after turn, also past slides that came back under new IDs', async () => {
    const deck = start();
    const editor = createDeckEditor(deck);
    const turn = async (ops: unknown[]) => {
      const read = await readDeck(deck);
      const { changes } = resolveChanges(ops, read, { context: NONE, can: CAN });
      return (await editor.apply(read, changes)).undo;
    };
    const first = await turn([{ op: 'set', slide: 2, object: '3', text: 'Costs fell by 5%' }]);
    const second = await turn([{ op: 'delete', slides: [2] }]);
    await editor.undo(second);
    expect(await editor.undo(first)).toEqual({ left: 0 });
    expect(texts(deck)[1]).toBe('Two | Costs fell');
  });

  it('says what PowerPoint didn’t take, and goes on with the rest', async () => {
    const deck = start();
    deck.adjust = (patch) => (patch.fontSize ? { ...patch, fontSize: 17 } : patch);
    const { applied } = await make(deck, [
      { op: 'set', slide: 1, object: '3', size: 24 },
      { op: 'add', as: [risks] },
    ]);
    expect(applied.differs).toEqual([{ slideId: 's1', shapeId: '3', key: 'fontSize', now: 17 }]);
    expect(deck.now.slides).toHaveLength(4);
  });

  it('stops between two steps, and what is done can be undone', async () => {
    const deck = start();
    const editor = createDeckEditor(deck);
    const read = await readDeck(deck);
    const { changes } = resolveChanges(
      [
        { op: 'set', slide: 1, object: '3', text: 'Shorter' },
        { op: 'delete', slides: [3] },
      ],
      read,
      { context: NONE, can: CAN },
    );
    const stop = new AbortController();
    const steps: string[] = [];
    const applied = await editor.apply(read, changes, {
      signal: stop.signal,
      progress: (kind) => {
        steps.push(kind);
        stop.abort();
      },
    });
    expect(steps).toEqual(['edit']);
    expect(applied.stopped).toBe(true);
    expect(deck.now.slides).toHaveLength(3);
    await editor.undo(applied.undo);
    expect(texts(deck)[0]).toBe('One | Revenue rose');
  });
});
