import { describe, expect, it } from 'vitest';
import { resolveChanges, type DeckChange } from '../src/agent/deck/changes';
import { deckListing, type DeckRead } from '../src/agent/deck/map';
import { deckRules } from '../src/agent/deck/prompt';
import type { MaterialContext } from '../src/presentation/types';
import { readOf, shape, title } from './helpers/deck';

const NONE: MaterialContext = { materials: [], includeImages: false };
const CAN = {
  ...{ remove: true, reorder: true, insert: true, backgrounds: true, copy: true },
  ...{ write: true, erase: true },
};
/** The number of a slide as it was put there, at the bottom right. */
const number = (id: string, text: string) =>
  shape(id, {
    ...{ name: `TrioBridge number${id}`.slice(0, 18), type: 'TextBox', text, alignment: 'Right' },
    ...{ left: 880, top: 506, width: 40, height: 22 },
    font: { name: 'Arial', size: 12, color: '#333333', bold: false },
  });
/** A cover without a number, and three slides that have one. PowerPoint counts ids by slide. */
const deck = () =>
  readOf([
    [title('Cover'), shape('3', { text: 'Board update' })],
    [
      title('Revenue'),
      shape('3', { text: '15 million after 12 in Q2 and 10 in Q1' }),
      number('4', '2'),
    ],
    [
      title('Costs'),
      shape('3', { text: 'Down by 1 million' }),
      shape('4', { text: 'Milk', top: 200 }),
      number('5', '3'),
    ],
    [title('Next'), shape('3', { text: 'Decide in 4 weeks' }), number('4', '4')],
  ]);
const resolve = (changes: unknown, said?: string, from: DeckRead = deck()) =>
  resolveChanges(changes, from, { context: NONE, can: CAN, said });
/** What is written, as slide/object and what it gets. */
const edits = (changes: DeckChange[]) =>
  changes.flatMap((one) => {
    if (one.kind !== 'edit') return [];
    const { slideId, shapeId, ...rest } = one.patch;
    return [[`${slideId}/${shapeId}`, rest] as const];
  });
const texts = (changes: DeckChange[]) =>
  edits(changes).map(([key, { text }]) => [key, text] as const);
const put = (changes: DeckChange[]) =>
  changes.flatMap((one) => (one.kind === 'text' ? one.boxes : []));
const risks = { title: 'Risks', layout: 'statement', subtitle: 'Rents may rise' };

describe('page numbers that were put on slides', () => {
  it('are told apart from what a slide says', () => {
    const { text } = deckListing(deck());
    expect(text).toContain('#4 number 880,506 40×22 12pt #333333 right "2"');
    expect(text).toContain('#4 text 40,200');
  });

  it('are changed on all slides by their name, and nothing else is', () => {
    for (const op of [
      { op: 'style', slides: 'all', role: 'number', size: 18 },
      { op: 'set', slides: 'all', object: 'number', size: 18 },
      { op: 'set', slides: [2, 3, 4], object: '#4', size: 18 },
      // The number of one slide, given for many: a look for all texts isn't meant.
      { op: 'style', slides: [2, 3, 4], object: '4', size: 18 },
      { op: 'style', slides: 'all', role: 'page number', size: 18 },
    ]) {
      const { changes, refused } = resolve([op]);
      expect(refused).toEqual([]);
      expect(edits(changes)).toEqual([
        ['s2/4', { fontSize: 18, top: 499, height: 29 }],
        ['s3/5', { fontSize: 18, top: 499, height: 29 }],
        ['s4/4', { fontSize: 18, top: 499, height: 29 }],
      ]);
    }
  });

  it('keep their looks when all texts get another one', () => {
    const { changes } = resolve([{ op: 'style', slides: 'all', role: 'text', size: 20 }]);
    expect(edits(changes).map(([key]) => key)).toEqual(['s1/3', 's2/3', 's3/3', 's3/4', 's4/3']);
  });

  it('are found where the id is that of another slide’s', () => {
    const { changes, refused } = resolve([
      { op: 'set', slide: 4, object: '5', text: 'Page 4' },
      { op: 'remove', slide: 2, objects: ['5'] },
    ]);
    expect(refused).toEqual([]);
    expect(texts(changes)).toEqual([
      ['s2/4', ''],
      ['s4/4', 'Page 4'],
    ]);
    // Where there is none, and for other objects, it is a mistake as before.
    expect(resolve([{ op: 'set', slide: 1, object: '4', size: 9 }]).refused).toHaveLength(1);
    expect(resolve([{ op: 'set', slide: 4, object: '9', size: 9 }]).refused).toHaveLength(1);
  });

  it('go from all slides at once', () => {
    for (const op of [
      { op: 'remove', slides: 'all', object: 'number' },
      { op: 'remove', slides: [1, 2, 3, 4], objects: ['number'] },
      { op: 'remove', object: '页码' },
    ]) {
      const { changes, refused } = resolve([op]);
      expect(refused).toEqual([]);
      expect(texts(changes)).toEqual([
        ['s2/4', ''],
        ['s3/5', ''],
        ['s4/4', ''],
      ]);
    }
    // Any other object needs its slide.
    expect(resolve([{ op: 'style', object: '3', size: 20 }]).refused).toEqual([
      '1. style: name the slides',
    ]);
    const none = resolve([{ op: 'remove', slide: 1, object: 'number' }]);
    expect(none.refused).toEqual(['1. remove: there is no page number on slide 1']);
  });

  it('are paired with their slides when both are lists', () => {
    // “Take the page numbers off” emptied the texts of five slides: #5 is the number on one.
    const pairs = { op: 'remove', slides: [2, 3, 4], objects: ['4', '5', '4'] };
    const { changes, refused } = resolve([pairs]);
    expect(refused).toEqual([]);
    expect(texts(changes)).toEqual([
      ['s2/4', ''],
      ['s3/5', ''],
      ['s4/4', ''],
    ]);
    // Without a pair for each, they are the numbers when all of them are the number somewhere.
    expect(texts(resolve([{ ...pairs, slides: 'all' }]).changes)).toEqual(texts(changes));
    expect(texts(resolve([{ ...pairs, objects: ['4', '5'] }]).changes)).toEqual(texts(changes));
    // Anything else is named slide by slide: ids count for one slide, and what goes is gone.
    const wide = resolve([{ op: 'remove', slides: [2, 3], objects: ['3', '4', '5'] }]);
    expect(wide.changes).toEqual([]);
    expect(wide.refused).toEqual([
      '1. remove: an id counts for one slide only. Give one remove for each slide',
    ]);
    // #9 is on neither, so #3 isn't meant for both.
    expect(resolve([{ op: 'remove', slides: [2, 3], objects: ['3', '9'] }]).changes).toEqual([]);
    const looks = { op: 'style', slides: [2, 3], objects: ['3', '4'], size: 20 };
    expect(edits(resolve([looks]).changes).map(([key]) => key)).toEqual([
      ...['s2/3', 's2/4'],
      ...['s3/3', 's3/4'],
    ]);
  });

  it('get another form, and figures that look like them stay', () => {
    const form = (n: number) => `${n} of 4`;
    const all = [
      ['s2/4', '2 of 4'],
      ['s3/5', '3 of 4'],
      ['s4/4', '4 of 4'],
    ];
    // By the number of each slide, as a model does that has nothing better.
    const each = [1, 2, 3, 4].map((n) => ({
      ...{ op: 'replace', slides: 'all' },
      ...{ find: String(n), with: form(n) },
    }));
    const { changes, refused } = resolve(each);
    expect(refused).toEqual([]);
    expect(texts(changes)).toEqual(all);
    const once = { op: 'replace', slides: 'all', find: '{page}', with: '{page} of {pages}' };
    expect(texts(resolve([once]).changes)).toEqual(all);
    const text = { op: 'text', slides: 'all', text: '{page} of {pages}' };
    // Where they are is as good as before when nothing is said of it.
    expect(edits(resolve([text], 'Write them as “2 of 4”').changes)).toEqual(
      all.map(([key, one]) => [key, { text: one, left: 862, width: 58 }]),
    );
    expect(put(resolve([text], 'Write them as “2 of 4”').changes)).toEqual([]);
  });

  it('are no figures of the deck', () => {
    // “It is 5 million, not 4”, and the last slide has the number 4.
    const { changes, refused } = resolve([
      { op: 'replace', slides: 'all', find: '4', with: '5' },
      { op: 'replace', slides: 'all', find: '1', with: '2' },
    ]);
    expect(refused).toEqual([]);
    expect(texts(changes)).toEqual([
      ['s3/3', 'Down by 2 million'],
      ['s4/3', 'Decide in 5 weeks'],
    ]);
  });

  it('move in their own size', () => {
    const from = deck();
    for (const { shapes } of from.snapshot.slides)
      for (const one of shapes)
        if (one.name.startsWith('TrioBridge'))
          Object.assign(one, { font: { ...one.font!, size: 20 }, height: 32, top: 496 });
    const { changes } = resolve(
      [{ op: 'text', slides: 'all', text: '{page}', place: 'top right' }],
      'Put the page numbers at the top right',
      from,
    );
    expect(edits(changes)).toEqual(['s2/4', 's3/5', 's4/4'].map((key) => [key, { top: 8 }]));
    expect(put(changes)).toEqual([]);
  });

  it('move when new ones are put there and the old ones are to go', () => {
    const next = { op: 'text', slides: 'all', text: '{page} / {pages}', place: 'bottom left' };
    const off = { op: 'remove', slides: 'all', object: 'number' };
    for (const both of [
      [next, off],
      [off, next],
    ]) {
      const { changes, refused } = resolve(both, 'Move the page numbers to the left');
      expect(refused).toEqual([]);
      expect(texts(changes)).toEqual([
        ['s2/4', '2 / 4'],
        ['s3/5', '3 / 4'],
        ['s4/4', '4 / 4'],
      ]);
      expect(edits(changes)[0][1]).toMatchObject({ left: 40, alignment: 'Left' });
    }
  });

  it('are flush with the side they are moved to', () => {
    const { changes } = resolve([
      { op: 'set', slide: 2, object: '4', x: 24, y: 506 },
      { op: 'set', slide: 3, object: '5', x: 460 },
      { op: 'set', slide: 4, object: '4', x: 890 },
    ]);
    expect(edits(changes)).toEqual([
      ['s2/4', { left: 24, alignment: 'Left' }],
      ['s3/5', { left: 460, alignment: 'Center' }],
      ['s4/4', { left: 890 }],
    ]);
  });

  it('are left alone once they are empty: nobody sees them', () => {
    const from = deck();
    from.snapshot.slides[1].shapes[2].text = '';
    const each = [2, 3, 4].map((slide, i) => ({
      ...{ op: 'set', slide, object: ['4', '5', '4'][i], y: 8 },
    }));
    expect(edits(resolve(each, undefined, from).changes).map(([key]) => key)).toEqual([
      ...['s3/5', 's4/4'],
    ]);
  });

  it('are known wherever they are on a slide', () => {
    const from = deck();
    Object.assign(from.snapshot.slides[2].shapes[3], { top: 8 });
    expect(deckListing(from).text).toContain('#5 number 880,8');
  });

  it('aren’t put on a slide without one, unless that is asked for', () => {
    const all = { op: 'text', slides: 'all', text: '{page}', place: 'bottom right' };
    const add = { op: 'add', after: 2, as: [risks] };
    // It comes along with something else: they are put right anyway.
    expect(resolve([add, all], 'Add a slide on risks').changes.map(({ kind }) => kind)).toEqual([
      'add',
    ]);
    const { changes } = resolve([all], 'Put a page number on the cover, too');
    expect(put(changes).map(({ slideId, box }) => [slideId, box.text])).toEqual([['s1', '1']]);
    const one = { ...all, slides: [1] };
    expect(put(resolve([one], 'Give the cover a number').changes)).toHaveLength(1);
    // With another place for all of them the cover still has none.
    const moved = { ...all, place: 'top right' };
    expect(put(resolve([moved], 'Page numbers at the top right').changes)).toEqual([]);
  });

  it('go where the others are on a slide that gets one later, and look like them', () => {
    const from = deck();
    for (const { shapes } of from.snapshot.slides)
      for (const one of shapes)
        if (one.name.startsWith('TrioBridge'))
          Object.assign(one, {
            ...{ top: 8, height: 29 },
            font: { name: 'Arial', size: 18, color: '#2447A8', bold: false },
          });
    for (const under of [undefined, 'number', '3']) {
      const one = { op: 'text', slides: [1], text: '{page}', under };
      const { changes, refused } = resolve([one], 'Give the cover a page number, too', from);
      expect(refused).toEqual([]);
      expect(put(changes)).toMatchObject([
        {
          slideId: 's1',
          box: { text: '1', top: 8, left: 880, fontSize: 18, fontColor: '#2447A8' },
        },
      ]);
    }
  });

  it('go to an edge, also where nothing is said of their place', () => {
    const from = readOf([
      [title('Cover')],
      [title('Full'), shape('3', { text: 'A lot', height: 420 })],
    ]);
    const op = { op: 'text', slides: 'all', text: '{page}', under: '2' };
    const place = (said?: string) => {
      const { changes, refused } = resolve([op], said, from);
      expect(refused).toEqual([]);
      return put(changes).map(({ box }) => [box.alignment, box.top > 270]);
    };
    expect(place('Add page numbers')).toEqual([
      ['Right', true],
      ['Right', true],
    ]);
    expect(place('每页左上角加上页码')).toEqual([
      ['Left', false],
      ['Left', false],
    ]);
    expect(place('每页左下角加上页码')[0]).toEqual(['Left', true]);
    expect(place('Number the slides at the bottom left')[0]).toEqual(['Left', true]);
    expect(place('在每页底部居中加页码')[0]).toEqual(['Center', true]);
  });

  it('need no room below anything to get another form', () => {
    const from = deck();
    from.snapshot.slides[1].shapes[1].height = 420;
    const op = { op: 'text', slides: [2, 3], text: 'Page {page}', under: '3' };
    const { changes, refused } = resolve([op], 'Write “Page 2”', from);
    expect(refused).toEqual([]);
    expect(texts(changes)).toEqual([
      ['s2/4', 'Page 2'],
      ['s3/5', 'Page 3'],
    ]);
  });

  it('may be given for slides that are only coming', () => {
    const { changes, refused } = resolve(
      [
        { op: 'add', after: 4, as: [risks] },
        { op: 'text', slides: [2, 3, 4, 5], text: '{page}', place: 'bottom right' },
      ],
      'Add a slide on risks at the end',
    );
    expect(refused).toEqual([]);
    expect(changes.map(({ kind }) => kind)).toEqual(['add']);
  });
});

describe('what the model is told of page numbers', () => {
  it('is how to change all of them, where texts can be put on slides', () => {
    const rules = deckRules(CAN);
    expect(rules).toContain('"role":"title|text|number|all"');
    expect(rules).toContain('{"op":"remove","slides":"all","object":"number"}');
    expect(deckRules({ ...CAN, write: false })).not.toMatch(/number[|"]/);
  });
});

describe('texts at one place', () => {
  it('don’t cover each other when they come with the same answer', () => {
    const { changes, refused } = resolve(
      [
        { op: 'text', slides: 'all', text: '{page} of {pages}', place: 'top right' },
        { op: 'text', slides: 'all', text: '{pages}', place: 'top right' },
        { op: 'text', slides: 'all', text: 'Internal', place: 'top left' },
        { op: 'text', slides: 'all', text: 'Draft', place: 'top left' },
      ],
      'Numbers at the top right',
    );
    expect(refused).toEqual([
      '2. text: “2 of 4” is at the top right of slide 2 already. Give this one another place, or leave it out',
      '4. text: “Internal” is at the top left of slide 1 already. Give this one another place, or leave it out',
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['edit', 'edit', 'edit', 'text']);
  });
});

describe('figures that are replaced', () => {
  it('are whole ones', () => {
    const from = readOf([
      [title('Sales'), shape('3', { text: '15, 1.5, 1,500 and 5 in Q5 of 2025' })],
    ]);
    const { changes } = resolve([{ op: 'replace', find: '5', with: '6' }], undefined, from);
    expect(texts(changes)).toEqual([['s1/3', '15, 1.5, 1,500 and 6 in Q5 of 2025']]);
    const year = resolve([{ op: 'replace', find: '2025', with: '2026' }], undefined, from);
    expect(texts(year.changes)).toEqual([['s1/3', '15, 1.5, 1,500 and 5 in Q5 of 2026']]);
    // With what stands beside them they are clear.
    const quarter = resolve([{ op: 'replace', find: 'Q5', with: 'Q4' }], undefined, from);
    expect(texts(quarter.changes)).toEqual([['s1/3', '15, 1.5, 1,500 and 5 in Q4 of 2025']]);
    const money = readOf([[title('Sales'), shape('3', { text: '第1页共15万元，FY2025' })]]);
    const more = resolve(
      [
        { op: 'replace', find: '15', with: '16' },
        { op: 'replace', find: '2025', with: '2026' },
      ],
      undefined,
      money,
    );
    expect(texts(more.changes)).toEqual([['s1/3', '第1页共16万元，FY2026']]);
  });
});

describe('a new slide', () => {
  it('may be given with its layout in place of the list', () => {
    const steps = [{ title: 'Choose' }, { title: 'Test' }];
    const { changes, refused } = resolve([
      { op: 'add', after: 4, as: 'process', title: 'New boxes', steps },
      { op: 'rebuild', slides: [3], as: 'statement', title: 'Costs fell by 1 million' },
    ]);
    expect(refused).toEqual([]);
    expect(changes.flatMap((one) => ('made' in one ? one.made.slides : []))).toMatchObject([
      { title: 'New boxes', layout: 'process' },
      { title: 'Costs fell by 1 million', layout: 'statement' },
    ]);
    expect(resolve([{ op: 'add', after: 4, as: 'process', steps }]).refused).toEqual([
      '1. add: slide “” in "as": it has no "title"',
    ]);
    expect(resolve([{ op: 'add', after: 4, as: 'slide' }]).refused).toEqual([
      '1. add: "as" is a list of slides, such as [{"title":"…","layout":"statement"}]',
    ]);
  });
});
