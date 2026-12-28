import { describe, expect, it, vi } from 'vitest';
import { createDeckEditor } from '../src/agent/deck/apply';
import { resolveChanges } from '../src/agent/deck/changes';
import { readDeck } from '../src/agent/deck/map';
import { FixedSlideError } from '../src/presentation/editing';
import { renderDeck } from '../src/presentation/render';
import { deckOf, shape, title } from './helpers/deck';
import { fakeDeck } from './helpers/deck-access';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn(async () => 'base64'),
}));

const NONE = { materials: [], includeImages: false };
const CAN = {
  insert: true,
  remove: true,
  reorder: true,
  backgrounds: true,
  copy: true,
  write: true,
  erase: true,
};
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

describe('objects that come and go', () => {
  const deck = () =>
    fakeDeck(
      deckOf([
        [title('One'), shape('3', { text: 'First' })],
        [title('Two'), shape('3', { text: 'Second' }), shape('4', { type: 'Image', name: 'Logo' })],
      ]),
    );

  it('puts texts on slides and takes them away again', async () => {
    const ppt = deck();
    const { editor, applied } = await make(ppt, [
      { op: 'set', slide: 1, object: '3', text: 'First of all' },
      { op: 'text', slides: 'all', text: '{page}', place: 'bottom right' },
    ]);
    expect(ppt.log).toEqual(['edit 1', 'write s1 s2']);
    expect(ppt.now.slides.map(({ shapes }) => shapes.slice(-1)[0].text)).toEqual(['1', '2']);
    // One of them has other words by now: that one is the person's.
    ppt.now.slides[1].shapes.slice(-1)[0].text = 'Page 2';
    expect(await editor.undo(applied.undo)).toEqual({ left: 1 });
    expect(ppt.now.slides.map(({ shapes }) => shapes.length)).toEqual([2, 4]);
    expect(ppt.now.slides[0].shapes[1].text).toBe('First');
  });

  describe('with the number of its slide', () => {
    const numbered = async () => {
      const ppt = start();
      await make(ppt, [
        { op: 'text', slides: 'all', text: '{page} / {pages}', place: 'bottom right' },
        { op: 'text', slides: 'all', text: 'Internal', place: 'bottom left' },
      ]);
      ppt.log.length = 0;
      return ppt;
    };
    const numbers = (ppt: ReturnType<typeof fakeDeck>) =>
      ppt.now.slides.map(({ shapes }) =>
        shapes.flatMap(({ text }) => (/\d \/ \d/.test(text ?? '') ? [text] : [])).join(),
      );

    it('is put right when slides come, go or move', async () => {
      const ppt = await numbered();
      expect(numbers(ppt)).toEqual(['1 / 3', '2 / 3', '3 / 3']);
      const { editor, applied } = await make(ppt, [{ op: 'add', after: 1, as: [risks] }]);
      expect(numbers(ppt)).toEqual(['1 / 4', '2 / 4', '3 / 4', '4 / 4']);
      // What else is on all slides is on the new one, too.
      expect(ppt.now.slides[1].shapes.map(({ text }) => text)).toContain('Internal');
      await editor.undo(applied.undo);
      expect(numbers(ppt)).toEqual(['1 / 3', '2 / 3', '3 / 3']);
      await make(ppt, [{ op: 'move', slides: [3], after: 0 }]);
      expect(ppt.now.slides[0].title).toBe('Three');
      expect(numbers(ppt)).toEqual(['1 / 3', '2 / 3', '3 / 3']);
      await make(ppt, [{ op: 'delete', slides: [1] }]);
      expect(numbers(ppt)).toEqual(['1 / 2', '2 / 2']);
    });

    it('is right where a deck is read quickly first, and looks like the others', async () => {
      const { now } = await numbered();
      const ppt = fakeDeck(now, [], { slow: true });
      const { applied, editor } = await make(ppt, [{ op: 'add', after: 1, as: [risks] }]);
      expect(numbers(ppt)).toEqual(['1 / 4', '2 / 4', '3 / 4', '4 / 4']);
      const own = ppt.now.slides[1].shapes.find(({ text }) => text === '2 / 4')!;
      const other = ppt.now.slides[2].shapes.find(({ text }) => text === '3 / 4')!;
      expect(own).toMatchObject({ font: other.font, top: other.top, alignment: 'Right' });
      await editor.undo(applied.undo);
      expect(numbers(ppt)).toEqual(['1 / 3', '2 / 3', '3 / 3']);
    });

    it('is right when slides come with it in one go', async () => {
      const ppt = start();
      const { editor, applied } = await make(ppt, [
        { op: 'text', slides: 'all', text: '{page} / {pages}', place: 'bottom right' },
        { op: 'add', after: 1, as: [risks] },
        { op: 'rebuild', slides: [2], as: [risks] },
      ]);
      expect(numbers(ppt)).toEqual(['1 / 4', '2 / 4', '3 / 4', '4 / 4']);
      await editor.undo(applied.undo);
      expect(numbers(ppt)).toEqual(['', '', '']);
      expect(ppt.now.slides.map(({ title: name }) => name)).toEqual(['One', 'Two', 'Three']);
    });

    it('is on a slide that is made again', async () => {
      const ppt = await numbered();
      await make(ppt, [{ op: 'rebuild', slides: [2], as: [risks] }]);
      expect(numbers(ppt)).toEqual(['1 / 3', '2 / 3', '3 / 3']);
      expect(ppt.now.slides[1].shapes.filter(({ text }) => text === 'Internal')).toHaveLength(1);
    });

    /** The number's object on each slide, by the slide's number. */
    const boxes = (ppt: ReturnType<typeof fakeDeck>) =>
      ppt.now.slides.map(({ shapes }, i) => ({
        slide: i + 1,
        object: shapes.find(({ text }) => /\d \/ \d/.test(text ?? ''))!.id,
      }));

    it('stays away once it is taken off, also from slides that come with that', async () => {
      const ppt = await numbered();
      const off = boxes(ppt).map((one) => ({ op: 'remove', ...one }));
      const { editor, applied } = await make(ppt, [...off, { op: 'add', after: 1, as: [risks] }]);
      expect(numbers(ppt)).toEqual(['', '', '', '']);
      // What the others still have is on the new one.
      expect(texts(ppt)[1]).toContain('Internal');
      await editor.undo(applied.undo);
      expect(numbers(ppt)).toEqual(['1 / 3', '2 / 3', '3 / 3']);
    });

    it('doesn’t come back where it goes together with a picture', async () => {
      const ppt = await numbered();
      const [first, second, third] = boxes(ppt);
      ppt.now.slides[2].shapes.push(shape('9', { type: 'Image', name: 'Logo' }));
      await make(ppt, [
        ...[first, second].map((one) => ({ op: 'remove', ...one })),
        { op: 'remove', slide: 3, objects: [third.object, '9'] },
      ]);
      expect(ppt.log.filter((one) => one.startsWith('erase'))).toHaveLength(1);
      expect(numbers(ppt)).toEqual(['', '', '']);
    });

    it('is gone once it has no words, and needs nothing more for that', async () => {
      const ppt = await numbered();
      const [first] = boxes(ppt);
      await make(ppt, [{ op: 'remove', ...first }]);
      ppt.log.length = 0;
      await make(ppt, [{ op: 'remove', ...first }]);
      expect(ppt.log).toEqual([]);
    });

    it('isn’t on what stands in for a slide that had none', async () => {
      const cover = [
        title('Cover'),
        shape('3', { text: 'Board update' }),
        shape('4', { type: 'Image', name: 'Logo' }),
      ];
      const ppt = fakeDeck(
        deckOf([
          cover,
          [title('One'), shape('3', { text: 'First' })],
          [title('Two'), shape('3', { text: 'Second' })],
        ]),
      );
      const text = '{page} / {pages}';
      await make(ppt, [{ op: 'text', slides: [2, 3], text, place: 'bottom right' }]);
      expect(numbers(ppt)).toEqual(['', '2 / 3', '3 / 3']);
      await make(ppt, [{ op: 'remove', slide: 1, object: '4' }]);
      expect(ppt.log.filter((one) => one.startsWith('erase'))).toHaveLength(1);
      expect(numbers(ppt)).toEqual(['', '2 / 3', '3 / 3']);
      await make(ppt, [{ op: 'duplicate', slide: 1, after: 3 }]);
      expect(numbers(ppt)).toEqual(['', '2 / 4', '3 / 4', '']);
      await make(ppt, [{ op: 'delete', slides: [4] }]);
      await make(ppt, [{ op: 'rebuild', slides: [1], as: [risks] }]);
      expect(numbers(ppt)).toEqual(['', '2 / 3', '3 / 3']);
      await make(ppt, [{ op: 'add', after: 1, as: [risks] }]);
      expect(numbers(ppt)).toEqual(['', '2 / 4', '3 / 4', '4 / 4']);
    });

    it('is put right on a few slides too, but then new ones get none', async () => {
      const ppt = fakeDeck(deckOf([...'abcdefghi'].map((name) => [title(name)])));
      const text = '{page} / {pages}';
      await make(ppt, [{ op: 'text', slides: [3, 4], text, place: 'bottom right' }]);
      await make(ppt, [{ op: 'add', after: 1, as: [risks] }]);
      expect(numbers(ppt).filter(Boolean)).toEqual(['4 / 10', '5 / 10']);
      // Also when more of them come with the slide.
      await make(ppt, [
        { op: 'text', slides: [1, 10], text, place: 'bottom left' },
        { op: 'add', after: 0, as: [risks] },
      ]);
      expect(numbers(ppt).filter(Boolean)).toEqual(['2 / 11', '5 / 11', '6 / 11', '11 / 11']);
    });

    it('has the look on new slides that it gets on the others', async () => {
      const ppt = await numbered();
      const larger = boxes(ppt).map((one) => ({ op: 'set', ...one, size: 18 }));
      await make(ppt, [...larger, { op: 'add', after: 1, as: [risks] }]);
      expect(numbers(ppt)).toEqual(['1 / 4', '2 / 4', '3 / 4', '4 / 4']);
      const sizes = ppt.now.slides.map(
        ({ shapes }) => shapes.find(({ text }) => /\d \/ \d/.test(text ?? ''))!.font!.size,
      );
      expect(sizes).toEqual([18, 18, 18, 18]);
    });

    it('is left alone where nothing moves, and where the person changed it', async () => {
      const ppt = await numbered();
      ppt.now.slides[1].shapes.find(({ text }) => text === '2 / 3')!.text = 'two';
      await make(ppt, [{ op: 'set', slide: 1, object: '3', text: 'Up' }]);
      expect(ppt.log).toEqual(['edit 1']);
      await make(ppt, [{ op: 'delete', slides: [1] }]);
      expect(ppt.now.slides[0].shapes.map(({ text }) => text)).toContain('two');
      expect(numbers(ppt)).toEqual(['', '2 / 2']);
    });
  });

  it('leaves no text behind when not all of them can be put there', async () => {
    const ppt = deck();
    const { write } = ppt;
    ppt.write = async (boxes, read) => {
      await write!(boxes.slice(0, 1), read);
      throw new Error('PowerPoint is busy.');
    };
    const number = { op: 'text', slides: 'all', text: '{page}', place: 'bottom right' };
    await expect(make(ppt, [number])).rejects.toThrow('busy');
    expect(ppt.now.slides.map(({ shapes }) => shapes.length)).toEqual([2, 3]);
  });

  it('takes objects off a copy that stands in for the slide, which can come back', async () => {
    const ppt = deck();
    const { editor, applied } = await make(ppt, [
      { op: 'remove', slide: 2, object: '4' },
      { op: 'move', slides: [2], after: 0 },
    ]);
    expect(ppt.log.slice(0, 3)).toEqual(['copy s2 after s2', 'erase copy-1/4', 'remove s2']);
    expect(ppt.now.slides.map(({ title: name }) => name)).toEqual(['Two', 'One']);
    expect(ppt.now.slides[0].shapes.map(({ id }) => id)).toEqual(['2', '3']);
    await editor.undo(applied.undo);
    expect(ppt.now.slides.map(({ title: name }) => name)).toEqual(['One', 'Two']);
    expect(ppt.now.slides[1].shapes.map(({ name }) => name)).toContain('Logo');
  });

  it('takes nothing off a slide when an object on it has gone by then', async () => {
    const ppt = deck();
    const editor = createDeckEditor(ppt);
    const read = await readDeck(ppt);
    const { changes } = resolveChanges([{ op: 'remove', slide: 2, object: '4' }], read, {
      context: NONE,
      can: CAN,
    });
    ppt.now.slides[1].shapes.pop();
    await expect(editor.apply(read, changes)).rejects.toThrow(
      '对象已经变化，没有删除。请再试一次。',
    );
    expect(ppt.now.slideIds).toEqual(['s1', 's2']);
  });

  it('leaves no copy behind when an object can’t be taken away', async () => {
    const ppt = deck();
    ppt.erase = async () => {
      throw new Error('PowerPoint is busy.');
    };
    await expect(make(ppt, [{ op: 'remove', slide: 2, object: '4' }])).rejects.toThrow('busy');
    expect(ppt.now.slideIds).toEqual(['s1', 's2']);
  });
});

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

  it('undo goes on when the person has deleted a new slide already', async () => {
    const deck = start();
    const { editor, applied } = await make(deck, [
      { op: 'set', slide: 1, object: '3', text: 'Up' },
      { op: 'add', after: 1, as: [risks, { ...risks, title: 'More risks' }] },
      { op: 'add', after: 3, as: [{ ...risks, title: 'Even more' }] },
    ]);
    await deck.discard!(['new-1', 'new-3'], deck.now);
    deck.log.length = 0;
    expect(await editor.undo(applied.undo)).toEqual({ left: 0 });
    expect(deck.log).toEqual(['discard new-2', 'edit 1']);
    expect(texts(deck)).toEqual(['One | Revenue rose', 'Two | Costs fell', 'Three | Open a store']);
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

  describe('where a slide couldn’t be brought back as it was', () => {
    // In the separate window: one with a picture behind it, for instance.
    const stuck = (fixed: string[], deck = start()) => {
      const { remove, copy } = deck;
      const check = (ids: string[]) => {
        if (ids.some((id) => fixed.includes(id))) throw new FixedSlideError('It stays.');
      };
      deck.remove = async (ids, read) => (check(ids), remove!(ids, read));
      deck.copy = async (id, after, read) => (check([id]), copy!(id, after, read));
      return deck;
    };

    it('that one stays, and the others go', async () => {
      const deck = stuck(['s1']);
      const { editor, applied } = await make(deck, [{ op: 'delete', slides: [1, 2, 3] }]);
      expect(deck.now.slideIds).toEqual(['s1']);
      expect(applied).toMatchObject({ fixed: [{ slideId: 's1', why: 'It stays.' }], skipped: [] });
      expect(applied.failed).toBeUndefined();
      expect(await editor.undo(applied.undo)).toEqual({ left: 0 });
      expect(texts(deck).map((one) => one.split(' ')[0])).toEqual(['One', 'Two', 'Three']);
    });

    it('a new one comes after it, and the rest is done', async () => {
      const deck = stuck(['s1']);
      const { editor, applied } = await make(deck, [
        { op: 'rebuild', slides: [1], as: [{ ...risks, notes: 'Revenue rose' }] },
        { op: 'add', after: 1, as: [{ ...risks, title: 'More risks' }] },
        { op: 'delete', slide: 3 },
      ]);
      expect(deck.now.slideIds).toEqual(['s1', 'new-1', 'new-2', 's2']);
      expect(applied).toMatchObject({ fixed: [{ slideId: 's1' }], kept: [], skipped: [] });
      await editor.undo(applied.undo);
      expect(texts(deck).map((one) => one.split(' ')[0])).toEqual(['One', 'Two', 'Three']);
    });

    it('its objects stay too, and it isn’t copied', async () => {
      const logo = shape('3', { type: 'Image', name: 'Logo', text: undefined });
      const deck = stuck(
        ['s1'],
        fakeDeck(deckOf([[title('One'), logo], [title('Two'), logo], [title('Three')]])),
      );
      const { changes, applied } = await make(deck, [
        { op: 'remove', slide: 1, object: '3' },
        { op: 'remove', slide: 2, object: '3' },
        { op: 'duplicate', slide: 1 },
        { op: 'duplicate', slide: 3 },
      ]);
      expect(deck.now.slides.map(({ title: name, shapes }) => [name, shapes.length])).toEqual([
        ...[
          ['One', 2],
          ['Two', 1],
          ['Three', 1],
          ['Three', 1],
        ],
      ]);
      expect(applied.fixed.map(({ slideId }) => slideId)).toEqual(['s1', 's1']);
      const about = changes.filter((one) => 'slideId' in one && one.slideId === 's1');
      expect(applied.skipped.sort()).toEqual(about.map(({ id }) => id).sort());
    });

    it('it says why when there is nothing else', async () => {
      await expect(make(stuck(['s2']), [{ op: 'delete', slide: 2 }])).rejects.toThrow('It stays.');
    });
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

  it('knows slides that come back under the IDs they had, or had once', async () => {
    const deck = start();
    const editor = createDeckEditor(deck);
    const turn = async (ops: unknown[]) => {
      const read = await readDeck(deck);
      const { changes, refused } = resolveChanges(ops, read, { context: NONE, can: CAN });
      expect(refused).toEqual([]);
      return (await editor.apply(read, changes)).undo;
    };
    deck.backAs = (id) => id;
    const first = await turn([{ op: 'set', slide: 2, object: '3', text: 'Costs fell by 5%' }]);
    await editor.undo(await turn([{ op: 'delete', slides: [2] }]));
    expect(deck.now.slideIds).toEqual(['s1', 's2', 's3']);
    // Another one in between, and then the first one again.
    deck.backAs = () => 's9';
    await editor.undo(await turn([{ op: 'delete', slides: [2] }]));
    expect(deck.now.slideIds).toEqual(['s1', 's9', 's3']);
    deck.backAs = () => 's2';
    await editor.undo(await turn([{ op: 'delete', slides: [2] }]));
    expect(await editor.undo(first)).toEqual({ left: 0 });
    await turn([{ op: 'duplicate', slide: 2 }]);
    expect(texts(deck).slice(1, 3)).toEqual(['Two | Costs fell', 'Two | Costs fell']);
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
