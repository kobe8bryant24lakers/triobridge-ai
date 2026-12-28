import { describe, expect, it, vi } from 'vitest';
import { createDeckEditor } from '../src/agent/deck/apply';
import { resolveChanges } from '../src/agent/deck/changes';
import { readDeck } from '../src/agent/deck/map';
import { renderDeck } from '../src/presentation/render';
import { deckOf, shape, title } from './helpers/deck';
import { fakeDeck } from './helpers/deck-access';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn(async () => 'base64'),
}));

const NONE = { materials: [], includeImages: false };
const CAN = { insert: true, remove: true, reorder: true, backgrounds: true, copy: true };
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

describe('speaker notes', () => {
  const drawn = () => vi.mocked(renderDeck).mock.calls.slice(-1)[0][0].slides;
  const statement = (title: string, notes?: string) => ({
    title,
    layout: 'statement',
    ...(notes && { notes }),
  });

  it('go on with the slide that is made again, before what is added to them', async () => {
    const deck = start();
    deck.spoken = { s2: 'Pause here.\nThen ask for questions.' };
    const { editor } = await make(deck, [
      {
        op: 'rebuild',
        slides: [2],
        as: [statement('Costs fell', 'Then ask for questions.\nNew')],
      },
    ]);
    expect(drawn()[0].notes).toBe('Pause here.\nThen ask for questions.\n\nNew');
    // They are the person's: the model doesn't get to see them.
    expect(editor.known.get('new-1')?.notes).toBe('Then ask for questions.\nNew');
  });

  it('go slide by slide, or all to the first when the slides aren’t the same number', async () => {
    const deck = start();
    deck.spoken = { s2: 'Two.', s3: 'Three.' };
    await make(deck, [
      { op: 'rebuild', slides: [2, 3], as: [statement('Costs fell'), statement('Open a store')] },
    ]);
    expect(drawn().map(({ notes }) => notes)).toEqual(['Two.', 'Three.']);
    const merged = start();
    merged.spoken = { s2: 'Two.', s3: 'Three.' };
    await make(merged, [
      { op: 'rebuild', slides: [2, 3], as: [statement('Costs fell. Open a store')] },
    ]);
    expect(drawn().map(({ notes }) => notes)).toEqual(['Two.\n\nThree.']);
  });

  it('are left where the old slide stays, and are no reason to stop', async () => {
    const deck = start();
    deck.spoken = { s2: 'Two.' };
    await make(deck, [{ op: 'rebuild', slides: [2], keep: true, as: [statement('Costs fell')] }]);
    expect(drawn()[0].notes).toBe('');
    deck.notes = async () => {
      throw new Error('PowerPoint doesn’t say.');
    };
    const { applied } = await make(deck, [
      { op: 'rebuild', slides: [3], as: [statement('Three. Costs fell')] },
    ]);
    expect(applied.failed).toBeUndefined();
  });
});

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

  it('what goes to one place comes there in the order it was asked for', async () => {
    const deck = start();
    const { editor, applied } = await make(deck, [
      { op: 'rebuild', slides: [2], as: [{ ...risks, notes: 'Costs fell' }] },
      { op: 'add', after: 2, as: [{ ...risks, title: 'First' }] },
      { op: 'add', after: 2, as: [{ ...risks, title: 'Second' }] },
      { op: 'add', after: 0, as: [{ ...risks, title: 'Cover' }] },
      { op: 'add', after: 0, as: [{ ...risks, title: 'Agenda' }] },
    ]);
    expect(deck.now.slideIds).toEqual(['new-4', 'new-5', 's1', 'new-1', 'new-2', 'new-3', 's3']);
    await editor.undo(applied.undo);
    expect(texts(deck).map((one) => one.split(' ')[0])).toEqual(['One', 'Two', 'Three']);
  });

  it('copies a slide before it changes it, and undo takes the copy out', async () => {
    const deck = start();
    const { editor, applied } = await make(deck, [
      { op: 'set', slide: 2, object: '3', text: 'Costs rose' },
      { op: 'duplicate', slide: 2 },
      { op: 'duplicate', slides: [1, 2], after: 3 },
      { op: 'add', after: 2, as: [risks] },
    ]);
    expect(texts(deck)).toEqual([
      'One | Revenue rose',
      'Two | Costs rose',
      'Two | Costs fell',
      'new-4',
      'Three | Open a store',
      'One | Revenue rose',
      'Two | Costs fell',
    ]);
    expect(applied.left).toEqual([]);
    expect(await editor.undo(applied.undo)).toEqual({ left: 0 });
    expect(texts(deck)).toEqual(['One | Revenue rose', 'Two | Costs fell', 'Three | Open a store']);
    expect(deck.now.slideIds).toEqual(['s1', 's2', 's3']);
  });

  it('changes a copy and not the slide it is from, whatever its objects are called now', async () => {
    const deck = start();
    const copy = deck.copy!.bind(deck);
    deck.copy = async (id, after, before) => {
      await copy(id, after, before);
      const made = deck.now.slides.find((slide) => slide.id.startsWith('copy-'))!;
      made.shapes = made.shapes.map((one) => ({ ...one, id: `new${one.id}` }));
    };
    const { editor, applied } = await make(deck, [
      { op: 'set', slide: 2, object: '2', text: 'Two, so far' },
      {
        op: 'duplicate',
        slide: 2,
        after: 3,
        set: [
          { object: '3', text: 'Costs in Berlin fell' },
          { object: '2', text: 'Berlin' },
        ],
      },
    ]);
    expect(texts(deck)).toEqual([
      'One | Revenue rose',
      'Two, so far | Costs fell',
      'Three | Open a store',
      'Berlin | Costs in Berlin fell',
    ]);
    expect([applied.left, applied.differs]).toEqual([[], []]);
    expect(await editor.undo(applied.undo)).toEqual({ left: 0 });
    expect(texts(deck)).toEqual(['One | Revenue rose', 'Two | Costs fell', 'Three | Open a store']);
  });

  it('undoes the change of a slide, also when the same one failed on its copy', async () => {
    const deck = start();
    const copy = deck.copy!.bind(deck);
    deck.copy = async (id, after, before) => {
      await copy(id, after, before);
      deck.now.slides.find((slide) => slide.id.startsWith('copy-'))!.shapes.shift();
    };
    const { editor, applied } = await make(deck, [
      { op: 'set', slide: 2, object: '2', text: 'Two, so far' },
      { op: 'duplicate', slide: 2, set: [{ object: '2', text: 'Berlin' }] },
    ]);
    expect(applied.left).toEqual([{ slideId: 's2', shapeId: '2', why: 'deleted' }]);
    expect(texts(deck)[1]).toBe('Two, so far | Costs fell');
    expect(await editor.undo(applied.undo)).toEqual({ left: 0 });
    expect(texts(deck)).toEqual(['One | Revenue rose', 'Two | Costs fell', 'Three | Open a store']);
  });

  it('says what of a copy PowerPoint didn’t take', async () => {
    const deck = start();
    deck.adjust = ({ slideId, ...patch }) => ({ ...patch, slideId, text: 'Berlin…' });
    const { applied } = await make(deck, [
      { op: 'duplicate', slide: 2, set: [{ object: '2', text: 'Berlin' }] },
    ]);
    // Under the names of the slide it is from, which is the one the list of changes knows.
    expect(applied.differs).toEqual([{ slideId: 's2', shapeId: '2', key: 'text', now: 'Berlin…' }]);
  });

  it('knows a slide that was made again when others are moved after it, or it is moved', async () => {
    const after = start();
    await make(after, [
      { op: 'rebuild', slides: [2], as: [{ ...risks, notes: 'Costs fell' }] },
      { op: 'move', slides: [1], after: 2 },
    ]);
    expect(after.now.slideIds).toEqual(['new-1', 's1', 's3']);
    const moved = start();
    await make(moved, [
      { op: 'rebuild', slides: [3], as: [{ ...risks, notes: 'Open a store' }, risks] },
      { op: 'move', slides: [3], after: 0 },
    ]);
    expect(moved.now.slideIds).toEqual(['new-1', 'new-2', 's1', 's2']);
  });

  it('moves a slide to where the one it was to follow has gone', async () => {
    const deck = start();
    await make(deck, [
      { op: 'delete', slides: [2] },
      { op: 'move', slides: [1], after: 2 },
      { op: 'move', slides: [3], after: 2 },
    ]);
    expect(deck.now.slideIds).toEqual(['s1', 's3']);
    const front = start();
    await make(front, [
      { op: 'delete', slides: [1] },
      { op: 'move', slides: [3], after: 1 },
    ]);
    expect(front.now.slideIds).toEqual(['s3', 's2']);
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
