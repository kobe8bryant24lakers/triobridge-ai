import { describe, expect, it } from 'vitest';
import { resolveChanges, type DeckChange } from '../src/agent/deck/changes';
import type { DeckRead } from '../src/agent/deck/map';
import type { MaterialContext } from '../src/presentation/types';
import { readOf, shape, title } from './helpers/deck';

const NONE: MaterialContext = { materials: [], includeImages: false };
const ALL = { remove: true, reorder: true, insert: true, backgrounds: true, copy: true };
const read = () =>
  readOf([
    [title('Quarter three'), shape('3', { text: 'The client paid. Client visits rose 12%.' })],
    [
      title('Plan'),
      shape('3', { text: 'Open a store' }),
      shape('4', { type: 'Image', name: 'Logo' }),
    ],
    [title('Thanks')],
  ]);
const resolve = (changes: unknown, from: DeckRead = read(), can = ALL) =>
  resolveChanges(changes, from, { context: NONE, can });
const only = <K extends DeckChange['kind']>(kind: K, changes: DeckChange[]) =>
  changes.filter((one): one is Extract<DeckChange, { kind: K }> => one.kind === kind);

describe('changes to what is there', () => {
  it('sets one object, by slide number and object id, in the model’s short names', () => {
    const { changes, refused } = resolve([
      {
        op: 'set',
        slide: 2,
        object: '3',
        text: 'Open a fourth store in May',
        size: 20,
        color: '#2447a8',
        align: 'center',
        x: 60,
        w: 500,
      },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      {
        slideId: 's2',
        shapeId: '3',
        text: 'Open a fourth store in May',
        fontSize: 20,
        fontColor: '#2447A8',
        alignment: 'Center',
        left: 60,
        width: 500,
      },
    ]);
  });

  it('takes colors as they are given: in an object, by name, or short', () => {
    const { changes, refused } = resolve([
      {
        op: 'set',
        slide: 2,
        object: '3',
        fill: { kind: 'solid', color: '#0078D7' },
        color: 'white',
        line: { kind: 'none' },
      },
      { op: 'style', slides: [1], role: 'title', color: '#fff', fill: 'transparent' },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch)).toMatchObject([
      { slideId: 's1', shapeId: '2', fontColor: '#FFFFFF' },
      { slideId: 's2', shapeId: '3', fillColor: '#0078D7', fontColor: '#FFFFFF' },
    ]);
    expect(resolve([{ op: 'set', slide: 2, object: '3', color: 'sky' }]).refused).toHaveLength(1);
  });

  it('takes a color that is given as the text for the color of the text', () => {
    // Three boxes said “#FFFFFF” on a slide, where they were to be white on blue.
    const { changes } = resolve([
      { op: 'set', slide: 2, object: '3', fill: '#0078D7', text: '#FFFFFF' },
    ]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's2', shapeId: '3', fillColor: '#0078D7', fontColor: '#FFFFFF' },
    ]);
  });

  it('keeps a text readable on the fill it gets', () => {
    const colors = (changes: object[]) =>
      only('edit', resolve(changes).changes).map(({ patch }) => [patch.fillColor, patch.fontColor]);
    // A model that means the text, or forgets it: dark on dark is meant by nobody.
    expect(colors([{ op: 'set', slide: 2, object: '3', fill: '#18202F' }])).toEqual([
      ['#18202F', '#FFFFFF'],
    ]);
    expect(
      colors([{ op: 'set', slide: 2, object: '3', color: '#FFFFFF', fill: '#FFF2CC' }]),
    ).toEqual([['#FFF2CC', '#111111']]);
    // What can be read stays as it was asked for.
    expect(colors([{ op: 'set', slide: 2, object: '3', fill: '#FFF2CC' }])).toEqual([
      ['#FFF2CC', undefined],
    ]);
    expect(
      colors([{ op: 'set', slide: 2, object: '3', color: '#FFFFFF', fill: '#0078D7' }]),
    ).toEqual([['#0078D7', '#FFFFFF']]);
  });

  it('several changes of one object become one, and one that changes nothing is dropped', () => {
    const { changes } = resolve([
      { op: 'style', slides: 'all', role: 'title', size: 30 },
      { op: 'set', slide: 1, object: '2', text: 'Revenue rose', size: 32 },
      { op: 'set', slide: 3, object: '#2', text: 'Thanks' },
    ]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's1', shapeId: '2', fontSize: 32, text: 'Revenue rose' },
      { slideId: 's2', shapeId: '2', fontSize: 30 },
      { slideId: 's3', shapeId: '2', fontSize: 30 },
    ]);
  });

  it('never writes markup onto a slide', () => {
    // “Make the 25% stand out” put <b><font color="#D70000">25%</font></b> into the sentence.
    const marked = 'The client paid. Client visits rose <b><font color="#D70000">12%</font></b>.';
    expect(resolve([{ op: 'set', slide: 1, object: '3', text: marked }])).toMatchObject({
      changes: [],
      refused: [expect.stringMatching(/^1\. set: a few words of a text can’t get looks/)],
    });
    // With another change it is that one, and new words come without their marks.
    const { changes } = resolve([
      { op: 'set', slide: 1, object: '3', text: marked, color: '#C00000' },
      { op: 'set', slide: 2, object: '3', text: 'Open **two** stores<br>in <i>May</i>' },
      {
        op: 'add',
        after: 3,
        as: [
          {
            title: '<b>Risks</b>',
            layout: 'bullets',
            bullets: ['**Rents** may rise', 'a < b > c'],
          },
        ],
      },
    ]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's1', shapeId: '3', fontColor: '#C00000' },
      { slideId: 's2', shapeId: '3', text: 'Open two stores\nin May' },
    ]);
    expect(only('add', changes)[0].made.slides[0]).toMatchObject({
      title: 'Risks',
      bullets: ['Rents may rise', 'a < b > c'],
    });
    // A deck that is about markup keeps it.
    const about = readOf([[title('HTML'), shape('3', { text: 'Use <b> for bold' })]]);
    expect(
      only(
        'edit',
        resolve([{ op: 'set', slide: 1, object: '3', text: 'Use <b> or <strong>' }], about).changes,
      )[0].patch.text,
    ).toBe('Use <b> or <strong>');
  });

  it('takes an empty text beside looks or a place for no change of the words', () => {
    // Nine page numbers were to move, and were gone.
    const { changes } = resolve([
      { op: 'set', slide: 2, object: '3', text: '', y: 200, size: 20 },
      { op: 'set', slide: 1, object: '3', text: '' },
    ]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's1', shapeId: '3', text: '' },
      { slideId: 's2', shapeId: '3', top: 200, fontSize: 20 },
    ]);
  });

  it('says what can’t be done when a few words are to stand out', () => {
    for (const op of [
      { op: 'replace', slides: [1], find: '12%', with: '<b>12%</b>' },
      { op: 'replace', slides: [1], find: '12%', with: '12%', color: '#FF0000', bold: true },
    ]) {
      const { changes, refused } = resolve([op]);
      expect(changes).toEqual([]);
      expect(refused[0]).toContain('a few words of a text can’t get looks of their own here');
    }
    // The same for the same is nothing to do, and nothing to come back to.
    const same = { op: 'replace', slides: [1], find: 'client', with: 'client' };
    expect(resolve([same])).toMatchObject({ changes: [], refused: [] });
  });

  it('takes a text away, with the box around it', () => {
    const from = readOf([
      [
        title('Cover'),
        shape('3', { text: 'October 2026' }),
        shape('4', { text: 'Draft', fill: '#FFF2CC', line: '#C00000' }),
        shape('5', { type: 'Image', name: 'Logo' }),
      ],
    ]);
    const { changes, refused } = resolve(
      [
        { op: 'remove', slide: 1, object: '3' },
        { op: 'remove', slide: 1, objects: ['#4', '5'] },
      ],
      from,
    );
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's1', shapeId: '3', text: '' },
      { slideId: 's1', shapeId: '4', text: '', fillColor: 'none', lineColor: 'none' },
    ]);
    expect(refused).toEqual([
      expect.stringMatching(/^2\. remove: only texts can be taken away here, and #5 is none/),
    ]);
  });

  it('has one number on a slide, which a new one takes the place of', () => {
    const can = { ...ALL, write: true };
    const from = read();
    const number = (text: string) => ({ op: 'text', slides: 'all', text, place: 'bottom right' });
    const [{ boxes }] = only('text', resolve([number('{page}')], from, can).changes);
    from.snapshot.slides.forEach((slide, i) => {
      const { box } = boxes[i];
      const font = { name: 'Arial', size: box.fontSize, color: box.fontColor, bold: false };
      slide.shapes.push({ ...shape(`9${i}`, { text: box.text }), ...box, font, id: `9${i}` });
    });
    // As they are they need no change.
    expect(resolve([number('{page}')], from, can).changes).toEqual([]);
    // Two slides were moved by hand: “update the page numbers”.
    from.snapshot.slides[1].shapes.slice(-1)[0].text = '3';
    from.snapshot.slides[2].shapes.slice(-1)[0].text = '3';
    const changed = resolve([number('{page}')], from, can).changes;
    expect(only('edit', changed).map(({ patch }) => [patch.slideId, patch.text])).toEqual([
      ['s2', '2'],
    ]);
    expect(only('text', changed)).toEqual([]);
    // Another form takes their place as well.
    const other = resolve([number('Slide {page}')], from, can).changes;
    expect(only('edit', other).map(({ patch }) => patch.text)).toEqual([
      'Slide 1',
      'Slide 2',
      'Slide 3',
    ]);
    expect(only('text', other)).toEqual([]);
  });

  it('puts a text below what a slide says, not below its number', () => {
    const can = { ...ALL, write: true };
    const from = read();
    const number = { op: 'text', slides: 'all', text: '{page} / {pages}', place: 'bottom right' };
    const [{ boxes }] = only('text', resolve([number], from, can).changes);
    from.snapshot.slides.forEach((slide, i) => {
      const { box } = boxes[i];
      const font = { name: 'Arial', size: box.fontSize, color: box.fontColor, bold: false };
      slide.shapes.push({ ...shape(`9${i}`, { text: box.text }), ...box, font, id: `9${i}` });
    });
    // There is no room right below the title: it goes below the last text of the slide.
    const phone = { op: 'text', slide: 2, text: 'Call 555', under: '2' };
    const { changes, refused } = resolve([phone], from, can);
    expect(refused).toEqual([]);
    expect(only('text', changes)[0].boxes[0].box.top).toBe(168);
  });

  it('puts a text on the slide that takes the place of one, and none on one that goes', () => {
    const can = { ...ALL, write: true };
    const risks = { title: 'Risks', layout: 'statement', subtitle: 'Rents may rise' };
    const { changes, refused } = resolve(
      [
        { op: 'text', slides: 'all', text: 'As of May', under: '3' },
        { op: 'rebuild', slides: [2], keep: true, as: [risks] },
        { op: 'rebuild', slides: [1], as: [risks] },
        { op: 'delete', slides: [3] },
      ],
      read(),
      can,
    );
    expect(refused).toEqual([]);
    const [{ boxes }] = only('text', changes);
    expect(boxes.map(({ slideId }) => slideId)).toEqual(['s1', 's2']);
    // What was below a text there is at the lower edge now, whatever the new slide holds.
    expect(boxes[0].box.top).toBeGreaterThan(490);
    expect(boxes[1].box.top).toBe(168);
  });

  it('counts texts and objects beside the selected ones on their slide', () => {
    const can = { ...ALL, write: true, erase: true };
    const { changes, beyond } = resolveChanges(
      [
        { op: 'remove', slide: 2, object: '4' },
        { op: 'text', slide: 2, text: 'Our logo', under: '3' },
        { op: 'text', slide: 1, text: 'Our logo', under: '3' },
      ],
      read(),
      { context: NONE, can, only: { slideId: 's2', shapeIds: ['4'] } },
    );
    expect(changes.map(({ kind }) => kind)).toEqual(['erase', 'text']);
    expect(beyond).toHaveLength(1);
  });

  it('puts the same text on a slide only once', () => {
    const can = { ...ALL, write: true };
    const number = { op: 'text', slides: 'all', text: '{page}', place: 'bottom right' };
    const { changes } = resolve([number, number, number], read(), can);
    expect(only('text', changes)).toHaveLength(1);
    const from = read();
    const [first] = only('text', changes)[0].boxes;
    from.snapshot.slides[0].shapes.push({ ...shape('9', { text: '1' }), ...first.box, id: '9' });
    const rest = only('text', resolve([number], from, can).changes);
    expect(rest[0].boxes.map(({ slideId }) => slideId)).toEqual(['s2', 's3']);
  });

  it('puts a text on a slide, or on all of them', () => {
    const can = { ...ALL, write: true };
    const { changes, refused } = resolve(
      [
        { op: 'text', slide: 2, text: 'Call 555', under: '#3' },
        { op: 'text', slides: 'all', text: '{page} / {pages}', place: 'bottom right', size: 11 },
      ],
      read(),
      can,
    );
    expect(refused).toEqual([]);
    const [one, all] = only('text', changes);
    expect(one).toMatchObject({ text: 'Call 555', boxes: [{ slideId: 's2' }] });
    expect(one.boxes[0].box).toMatchObject({ text: 'Call 555', left: 40, top: 168 });
    expect(all.boxes.map(({ slideId, box }) => [slideId, box.text, box.fontSize])).toEqual([
      ['s1', '1 / 3', 11],
      ['s2', '2 / 3', 11],
      ['s3', '3 / 3', 11],
    ]);
    // Each has a name of its own, by which it is found again.
    const names = [one, all].flatMap(({ boxes }) => boxes.map(({ box }) => box.name));
    expect(new Set(names).size).toBe(4);
    expect(resolve([{ op: 'text', slide: 2, text: 'Call 555' }]).refused).toEqual([
      '1. text: a text can’t be put on a slide here; say so',
    ]);
    expect(resolve([{ op: 'text', slide: 2, text: ' ' }], read(), can).refused).toHaveLength(1);
  });

  it('puts no words where a picture is asked for', () => {
    const can = { ...ALL, write: true };
    const put = (text: string, said: string) =>
      resolveChanges([{ op: 'text', slides: 'all', text, place: 'top right' }], read(), {
        ...{ context: NONE, can, said },
      });
    for (const text of ['Logo', '[Logo here]', 'Company logo', 'Your logo placeholder']) {
      const { changes, refused } = put(text, 'Put our logo in the top right corner');
      expect(changes).toEqual([]);
      expect(refused[0]).toContain('words in place of a picture are of no use');
    }
    for (const text of ['公司 Logo', '（此处放图片）', '图标占位符'])
      expect(put(text, '右上角放上我们的 logo').changes).toEqual([]);
    for (const text of ['Insert > Pictures > Logo', 'Logo goes here'])
      expect(put(text, 'Put our logo in the top right corner').changes).toEqual([]);
    // Other words are what somebody wants there.
    const both = 'Put our logo at the top, and “Logo refresh in May” below it';
    expect(put('Logo refresh in May', both).changes).toHaveLength(1);
    expect(put('Board update', 'Put our logo at the top').changes).toHaveLength(1);
    expect(put('Logo', 'Write “Logo” at the top right').changes).toHaveLength(1);
  });

  it('leaves out a slide of the deck that comes along with the one made again', () => {
    // Two slides were to be one, and the last one of the deck came after it once more.
    const slide = (name: string) => ({ title: name, layout: 'statement', subtitle: 'In May' });
    const titles = (as: object[], slides = [1, 2]) =>
      only(
        'rebuild',
        resolve([{ op: 'rebuild', slides, keep: true, as }]).changes,
      )[0].made.slides.map(({ title: name }) => name);
    expect(titles([slide('Quarter and plan'), slide('thanks ')])).toEqual(['Quarter and plan']);
    expect(titles([slide('Quarter three'), slide('Plan')])).toEqual(['Quarter three', 'Plan']);
    expect(titles([slide('Thanks')])).toEqual(['Thanks']);
  });

  it('makes a slide again without the objects that are to go from it', () => {
    const can = { ...ALL, erase: true };
    const as = [{ title: 'Plan', layout: 'bullets', bullets: ['Open a store'] }];
    const both = [
      { op: 'remove', slide: 2, object: '4' },
      { op: 'rebuild', slides: [2], as },
    ];
    const { changes, refused } = resolve(both, read(), can);
    expect(refused).toEqual([]);
    expect(changes.map(({ kind }) => kind)).toEqual(['rebuild']);
    // Without a word on the picture it would get lost.
    expect(resolve(both.slice(1), read(), can).refused).toHaveLength(1);
  });

  it('puts a text at the same place on all slides', () => {
    const from = readOf([
      [title('Cover')].map((one) => ({ ...one, left: 90 })),
      [title('Plan'), shape('3', { text: 'Open a store' })],
      [title('Thanks')],
    ]);
    const number = { op: 'text', slides: 'all', text: '{page}', place: 'bottom right' };
    const can = { ...ALL, write: true };
    const [{ boxes }] = only('text', resolve([number], from, can).changes);
    expect(new Set(boxes.map(({ box }) => box.left + box.width))).toEqual(new Set([920]));
  });

  it('takes a slide out when all that is on it is to go', () => {
    const all = [{ op: 'remove', slide: 2, objects: ['2', '3', '4', '9'] }];
    expect(resolve(all)).toMatchObject({
      changes: [{ kind: 'delete', slideIds: ['s2'] }],
      refused: [],
    });
    // Where slides can't be deleted it stays as it is: an empty one is of no use to anybody.
    expect(resolve(all, read(), { ...ALL, remove: false })).toMatchObject({
      changes: [],
      refused: [expect.stringMatching(/^1\. remove: that would leave slide 2 empty/)],
    });
    // One that isn't there is no reason to leave the others.
    expect(resolve([{ op: 'remove', slide: 2, objects: ['3', '9'] }]).changes).toMatchObject([
      { kind: 'edit', patch: { shapeId: '3', text: '' } },
    ]);
  });

  it('takes pictures and other objects off a slide, where that can be undone', () => {
    const from = readOf([
      [
        title('Cover'),
        shape('3', { text: 'October 2026' }),
        shape('5', { type: 'Image', name: 'Logo' }),
        shape('6', { type: 'Image', name: 'Photo' }),
      ],
    ]);
    const can = { ...ALL, erase: true };
    const { changes, refused } = resolve(
      [
        { op: 'remove', slide: 1, objects: ['5', '3'] },
        { op: 'remove', slide: 1, object: '6' },
      ],
      from,
      can,
    );
    expect(refused).toEqual([]);
    // Texts that go with others go the same way.
    expect(changes).toEqual([
      { id: expect.any(String), kind: 'erase', slideId: 's1', shapeIds: ['3', '5', '6'] },
    ]);
    // A text alone is emptied: that is quicker, and needs no copy of the slide.
    expect(resolve([{ op: 'remove', slide: 1, object: '3' }], from, can).changes).toMatchObject([
      { kind: 'edit', patch: { shapeId: '3', text: '' } },
    ]);
  });

  it('works out the places of objects that are to be arranged', () => {
    const three = () =>
      readOf([
        [
          title('Quarters'),
          ...['3', '4', '5'].map((id, i) => shape(id, { text: `Q${id}`, top: 100 + 60 * i })),
        ],
      ]);
    const places = (op: object) =>
      only('edit', resolve([{ op: 'arrange', slide: 1, ...op }], three()).changes).map(
        ({ patch: { shapeId, left, top } }) => [shapeId, left, top],
      );
    expect(places({ objects: ['3', '4', '5'], gap: 20 })).toEqual([
      ['4', undefined, 180],
      ['5', undefined, 260],
    ]);
    // Three lines stay lines, unless it is said that they are to stand beside each other.
    expect(places({ as: 'row', gap: 20 }).map(([, left]) => left)).toEqual([undefined, undefined]);
    const beside = resolveChanges([{ op: 'arrange', slide: 1, as: 'row', gap: 20 }], three(), {
      context: NONE,
      can: ALL,
      turns: true,
    }).changes;
    expect(new Set(only('edit', beside).map(({ patch }) => patch.left)).size).toBe(3);
    // Without a list it is about the texts, or about what is selected.
    expect(places({ gap: 20 })).toHaveLength(2);
    const { changes } = resolveChanges([{ op: 'arrange', slide: 1, gap: 20 }], three(), {
      context: NONE,
      can: ALL,
      only: { slideId: 's1', shapeIds: ['4', '5'] },
    });
    expect(only('edit', changes).map(({ patch }) => [patch.shapeId, patch.top])).toEqual([
      ['5', 240],
    ]);
    // What was set before counts: a box that is made higher takes more room.
    const { changes: higher } = resolve(
      [
        { op: 'set', slide: 1, object: '3', h: 90 },
        { op: 'arrange', slide: 1, objects: ['3', '4', '5'], gap: 20 },
      ],
      three(),
    );
    expect(only('edit', higher).map(({ patch }) => [patch.shapeId, patch.top])).toEqual([
      ['3', undefined],
      ['4', 210],
      ['5', 290],
    ]);
  });

  it('replaces words wherever they are, in the case they are written in', () => {
    const { changes, refused } = resolve([
      { op: 'replace', slides: 'all', find: 'client', with: 'customer' },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch.text)).toEqual([
      'The customer paid. Customer visits rose 12%.',
    ]);
    expect(resolve([{ op: 'replace', find: 'supplier', with: 'vendor' }]).refused[0]).toMatch(
      /“supplier” is on none of these slides/,
    );
  });

  it('takes a text away that is replaced with nothing', () => {
    const { changes } = resolve([{ op: 'replace', slides: [2], find: 'Open a store', with: '' }]);
    expect(only('edit', changes).map(({ patch }) => patch)).toEqual([
      { slideId: 's2', shapeId: '3', text: '' },
    ]);
  });

  it('knows a new text for an object under another name', () => {
    const { changes, refused } = resolve([
      { op: 'replace', slides: [1, 2], find: '', with: '' },
      { op: 'replace', slides: [2], object: '2', text: 'Open a store in May' },
      { op: 'set', slides: [3], object: '2', text: 'Thank you' },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => [patch.slideId, patch.text])).toEqual([
      ['s2', 'Open a store in May'],
      ['s3', 'Thank you'],
    ]);
  });

  it('takes words that the same answer has changed already for found', () => {
    const { changes, refused } = resolve([
      { op: 'set', slide: 1, object: '2', text: 'Quarter four' },
      { op: 'replace', slides: 'all', find: 'Quarter three', with: 'Quarter four' },
    ]);
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch.text)).toEqual(['Quarter four']);
  });

  it('finds words whatever spaces are between them', () => {
    const spaced = readOf([
      [title('经营部　2026 年 10 月'), shape('3', { text: 'Coffee\u00a0House' })],
    ]);
    const { changes, refused } = resolve(
      [
        { op: 'replace', find: '经营部 2026 年 10 月', with: 'Operations, October 2026' },
        { op: 'replace', find: 'Coffee House', with: 'Bean House' },
      ],
      spaced,
    );
    expect(refused).toEqual([]);
    expect(only('edit', changes).map(({ patch }) => patch.text)).toEqual([
      'Operations, October 2026',
      'Bean House',
    ]);
    // Words can be taken out, too, at the beginning of a sentence as well.
    const without = resolve([{ op: 'replace', find: 'client ', with: '' }]);
    expect(only('edit', without.changes).map(({ patch }) => patch.text)).toEqual([
      'The paid. visits rose 12%.',
    ]);
  });

  it('takes a title for a title when it is replaced by a longer one', () => {
    // A small model gave the titles of a deck new words this way, and the texts got them, too.
    const deck = readOf([
      [title('Revenue'), shape('3', { text: 'Revenue was 15 million, and revenue rose' })],
      [title('Next'), shape('3', { text: 'Rents could rise next year' })],
    ]);
    const { changes } = resolve(
      [
        { op: 'replace', slides: [1], find: 'Revenue', with: 'Revenue performance' },
        { op: 'replace', slides: 'all', find: 'Next', with: 'Next steps' },
      ],
      deck,
    );
    expect(
      only('edit', changes).map(({ patch }) => [patch.slideId, patch.shapeId, patch.text]),
    ).toEqual([
      ['s1', '2', 'Revenue performance'],
      ['s2', '2', 'Next steps'],
    ]);
    // Another name for the same thing goes everywhere.
    const renamed = resolve([{ op: 'replace', find: 'Revenue', with: 'Turnover' }], deck);
    expect(only('edit', renamed.changes).map(({ patch }) => patch.text)).toEqual([
      'Turnover',
      'Turnover was 15 million, and turnover rose',
    ]);
  });

  it('says which objects a slide has when another one is named', () => {
    const { refused } = resolve([{ op: 'set', slide: 2, object: '6', text: 'x' }]);
    expect(refused).toEqual([
      '1. set: slide 2 has no object 6, only #2 “Plan”, #3 “Open a store”, #4 (Image). A text with several paragraphs is one object. Nothing can be put on a slide with set: make the slide again with all that is on it, or say that this can’t be done here and change nothing',
    ]);
  });

  it('keeps what can be made when something else can’t, and says why for each', () => {
    const { changes, refused } = resolve([
      { op: 'set', slide: 9, object: '3', size: 20 },
      { op: 'set', slide: 2, object: '4', text: 'words on a picture' },
      { op: 'set', slide: 2, object: '3', x: 900 },
      { op: 'set', slide: 2, object: '77', size: 20 },
      { op: 'paint', slide: 2 },
      'nonsense',
      { op: 'set', slide: 1, object: '3', size: 20 },
    ]);
    expect(changes).toHaveLength(1);
    expect(refused).toHaveLength(6);
    expect(refused[0]).toMatch(/^1\. set: there is no slide 9; the deck has 3/);
    expect(refused[3]).toMatch(/^4\. set: slide 2 has no object 77/);
    expect(refused[4]).toMatch(/^5\. paint: there is no such op/);
  });

  it('sets backgrounds, where PowerPoint can', () => {
    const fill = { kind: 'solid', color: '#101820' };
    const { changes } = resolve([{ op: 'background', slides: [1, 3], fill }]);
    expect(only('background', changes).map(({ slideId }) => slideId)).toEqual(['s1', 's3']);
    expect(
      resolve([{ op: 'background', slides: 'all', fill }], read(), { ...ALL, backgrounds: false })
        .refused[0],
    ).toMatch(/can’t change backgrounds/);
  });

  it('takes a background away, however that is put', () => {
    for (const none of ['none', { kind: 'none' }, { kind: 'solid', color: 'none' }]) {
      const { changes, refused } = resolve([{ op: 'background', slides: [2], fill: none }]);
      expect(refused).toEqual([]);
      expect(only('background', changes)[0].fill).toEqual({ kind: 'master' });
    }
    const [plain] = only(
      'background',
      resolve([{ op: 'background', slides: [2], fill: '#ADD8E6' }]).changes,
    );
    expect(plain.fill).toEqual({ kind: 'solid', color: '#ADD8E6' });
  });
});

describe('slides', () => {
  const risks = {
    title: 'Three risks to watch',
    layout: 'process',
    steps: [
      { title: 'Rent', detail: 'May rise by 5%' },
      { title: 'Hiring', detail: 'Two baristas are missing' },
    ],
  };
  const growth = {
    title: 'Revenue grew every quarter',
    layout: 'chart',
    chart: {
      type: 'column',
      unit: 'k€',
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: 'Revenue', values: [10, 12, 15] }],
    },
  };

  it('adds slides after a number, with charts from figures given in place', () => {
    const { changes, refused } = resolve([{ op: 'add', after: 2, as: [risks, growth] }]);
    expect(refused).toEqual([]);
    const [added] = only('add', changes);
    expect(added.afterId).toBe('s2');
    expect(added.made.slides.map(({ title }) => title)).toEqual([risks.title, growth.title]);
    const { chart } = added.made.slides[1];
    const table = added.made.context.materials
      .flatMap(({ tables }) => tables)
      .find(({ id }) => id === chart!.tableId);
    expect(table).toMatchObject({
      headers: ['', 'Revenue'],
      rows: [
        ['Q1', 10],
        ['Q2', 12],
        ['Q3', 15],
      ],
    });
    expect(added.made.theme.font).toBe('Arial');
    // At the front, and at the end when it isn't said where.
    expect(only('add', resolve([{ op: 'add', after: 0, as: [risks] }]).changes)[0].afterId).toBe(
      undefined,
    );
    expect(only('add', resolve([{ op: 'add', as: [risks] }]).changes)[0].afterId).toBe('s3');
  });

  it('takes notes that stand alone for those of the slide before', () => {
    const { changes, refused } = resolve([
      {
        op: 'add',
        after: 1,
        as: [
          { title: 'Satisfaction', layout: 'bullets', bullets: ['To be added'], notes: 'Ask ten.' },
          { notes: 'Add the survey here.' },
          { title: 'Next', layout: 'statement' },
        ],
      },
    ]);
    expect(refused).toEqual([]);
    expect(only('add', changes)[0].made.slides.map(({ title, notes }) => [title, notes])).toEqual([
      ['Satisfaction', 'Ask ten.\nAdd the survey here.'],
      ['Next', ''],
    ]);
  });

  it('puts a chart that stands alone on the slide before it', () => {
    const { changes, refused } = resolve([
      {
        op: 'rebuild',
        slides: [1],
        as: [
          { title: 'Visits rose', layout: 'dashboard', metrics: [{ label: 'Up', value: '12%' }] },
          { chart: growth.chart },
          { title: 'Next', layout: 'bullets', text: 'Hire\nTrain' },
          { title: 'We grow', layout: 'statement', text: 'By 12% a year' },
        ],
      },
    ]);
    expect(refused).toEqual([]);
    expect(only('rebuild', changes)[0].made.slides).toMatchObject([
      { title: 'Visits rose', layout: 'dashboard', chart: { type: 'column' } },
      { title: 'Next', layout: 'bullets', bullets: ['Hire', 'Train'] },
      { title: 'We grow', layout: 'statement', subtitle: 'By 12% a year' },
    ]);
  });

  it('names a chart of several series by what they are, not by the slide’s title', () => {
    const chart = (...names: string[]) => ({
      ...growth,
      chart: { ...growth.chart, series: names.map((name) => ({ name, values: [10, 12, 15] })) },
    });
    const named = (slide: object) =>
      only('add', resolve([{ op: 'add', as: [slide] }]).changes)[0].made.context.materials.flatMap(
        ({ tables }) => tables,
      )[0].name;
    expect(named(chart('Revenue', 'Costs'))).toBe('Revenue, Costs');
    expect(named(chart('营收', '成本'))).toBe('营收、成本');
  });

  it('takes the rows of a table as lists or by their headers', () => {
    const headers = ['Quarter', 'Revenue', 'Costs'];
    const table = (rows: unknown[]) =>
      resolve([
        {
          op: 'add',
          after: 1,
          as: [{ title: 'Quarters', layout: 'table', table: { headers, rows } }],
        },
      ]);
    const cells = ({ changes }: ReturnType<typeof table>) =>
      only('add', changes)[0].made.context.materials.flatMap(({ tables }) => tables)[0].rows;
    const rows = [
      ['Q1', 10, 7],
      ['Q2', 12, null],
    ];
    expect(
      cells(
        table([
          ['Q1', 10, 7],
          ['Q2', 12],
        ]),
      ),
    ).toEqual(rows);
    expect(
      cells(
        table([
          { Quarter: 'Q1', Revenue: 10, Costs: 7 },
          { Quarter: 'Q2', Revenue: 12 },
        ]),
      ),
    ).toEqual(rows);
    const { refused } = table([{ headers: ['Q1', 'Q2'], values: [10, 12] }]);
    expect(refused[0]).toContain('one cell for every header, such as ["Q1", 10, 7]');
  });

  it('adds a slide that is still to be filled, and says so on it', () => {
    const { changes, refused } = resolve([
      { op: 'add', after: 1, as: [{ title: 'Risks', layout: 'bullets', bullets: [] }] },
      { op: 'add', after: 1, as: [{ title: '潜在风险', layout: 'comparison' }] },
      // Words under a name that no slide has are what it says.
      { op: 'add', after: 1, as: [{ title: 'Next', layout: 'bullets', remarks: ['Hire two'] }] },
    ]);
    expect(refused).toEqual([]);
    expect(only('add', changes).map(({ made }) => made.slides[0].bullets)).toEqual([
      ['To be added'],
      ['待补充'],
      ['Hire two'],
    ]);
  });

  it('says what a new slide lacks or has too much of', () => {
    const { refused, changes } = resolve([
      { op: 'rebuild', slides: [1], as: [{ title: 'Empty', layout: 'bullets' }] },
      { op: 'add', after: 1, as: [{ ...risks, title: 'x'.repeat(65) }] },
      { op: 'add', after: 1, as: [] },
      { op: 'rebuild', slides: [3], as: [{ title: 'Cards', layout: 'dashboard' }] },
      { op: 'add', after: 1, as: [{ layout: 'statement' }] },
    ]);
    expect(changes).toEqual([]);
    expect(refused).toHaveLength(5);
    // In the words of the form, whatever language the pane is in: that is what the model can mend.
    expect(refused[0]).toBe(
      '1. rebuild: slide “Empty” in "as": its layout bullets needs "bullets", and that is missing',
    );
    expect(refused[3]).toContain('its layout dashboard needs "metrics"');
    expect(refused[4]).toContain('it has no "title"');
  });

  it('makes a slide again in place of the old one, in its look', () => {
    const { changes, refused } = resolve([
      { op: 'rebuild', slides: [1], as: [{ ...risks, notes: 'Client visits rose 12%.' }] },
      // What is done to a slide that goes is no longer needed.
      { op: 'set', slide: 1, object: '3', size: 30 },
    ]);
    expect(refused).toEqual([]);
    expect(changes).toHaveLength(1);
    expect(only('rebuild', changes)[0]).toMatchObject({ slideIds: ['s1'], keep: false });
  });

  it('never throws away a picture, a chart or a table that the new slide lacks', () => {
    const plan = { op: 'rebuild', slides: [2], as: [risks] };
    const { refused } = resolve([plan]);
    expect(refused[0]).toMatch(/slide 2 has 1 picture/);
    expect(refused[0]).toMatch(/"keep": true/);
    expect(only('rebuild', resolve([{ ...plan, keep: true }]).changes)[0].keep).toBe(true);
    // The same where slides can't be taken out here.
    const kept = resolve([{ ...plan, slides: [1] }], read(), { ...ALL, remove: false });
    expect(only('rebuild', kept.changes)[0].keep).toBe(true);
  });

  it('says so when there is no text for a look to go on', () => {
    // A slide with a title and a chart: “bigger” found nothing, and was called done.
    const chart = readOf([[title('Sales'), shape('9', { type: 'Chart', name: 'Chart 9' })]]);
    const { refused, changes } = resolve(
      [{ op: 'style', slides: [1], role: 'text', size: 30 }],
      chart,
    );
    expect(changes).toEqual([]);
    expect(refused[0]).toContain('slide 1 has no text besides its title');
    expect(resolve([{ op: 'style', slides: [1], role: 'title', size: 30 }], chart).refused).toEqual(
      [],
    );
  });

  it('gives the selected objects a look that is meant for the slide', () => {
    const { changes, beyond } = resolveChanges(
      [{ op: 'style', slides: [2], role: 'all', color: '#FFFFFF', fill: '#2447A8' }],
      read(),
      { context: NONE, can: ALL, only: { slideId: 's2', shapeIds: ['3'] } },
    );
    expect(only('edit', changes).map(({ patch }) => patch.shapeId)).toEqual(['3']);
    expect(beyond).toEqual([]);
  });

  it('takes “end” for a place', () => {
    const { changes } = resolve([
      { op: 'move', slides: [1], after: 'end' },
      { op: 'add', after: 'end', as: [risks] },
      { op: 'duplicate', slide: 1, after: 'End' },
    ]);
    expect(changes.map((one) => 'afterId' in one && one.afterId)).toEqual(['s3', 's3', 's3']);
    // The last slide is at the end already: the others go before it.
    expect(resolve([{ op: 'move', slides: [2, 3], after: 'end' }]).refused).toHaveLength(1);
    expect(resolve([{ op: 'move', slides: [1, 3], after: 'end' }]).changes).toMatchObject([
      { kind: 'move', slideIds: ['s1', 's3'], afterId: 's2' },
    ]);
  });

  it('gives a chart it made another form, with all that is on the slide now', () => {
    const from = readOf([
      [
        // The title was changed after the slide was made.
        title('Revenue is up by half'),
        shape('3', { text: '12%\nGrowth' }),
        shape('4', { type: 'Chart', name: 'Chart 4' }),
      ],
    ]);
    const made = {
      title: 'Revenue',
      layout: 'dashboard' as const,
      metrics: [{ label: 'Growth', value: '12%', detail: '' }],
      notes: 'Pause.',
      sources: [],
    };
    const rows = [
      ['', 'Revenue', 'Costs'],
      ['Q1', 10, 7],
      ['Q2', 15, 9],
    ];
    const chart = { type: 'column', unit: 'k€', rows };
    const known = new Map([['s1', { layout: made.layout, chart, slide: made }]]);
    for (const asked of [
      { type: 'line' },
      { chart: { type: 'Line chart' } },
      { text: null, layout: 'chart', chartType: 'line' },
    ]) {
      const { changes, refused, saved } = resolve(
        [{ op: 'set', slide: 1, object: '4', ...asked }],
        { ...from, known },
      );
      expect([refused, saved]).toEqual([[], 0]);
      const [{ made: again, slideIds }] = only('rebuild', changes);
      expect(slideIds).toEqual(['s1']);
      expect(again.slides[0]).toMatchObject({
        title: 'Revenue is up by half',
        layout: 'dashboard',
        metrics: made.metrics,
        notes: 'Pause.',
        chart: { type: 'line', unit: 'k€' },
      });
      expect(again.context.materials.flatMap(({ tables }) => tables)[0].rows).toEqual(
        rows.slice(1),
      );
    }
    // A text beside it is still a text.
    const text = { op: 'set', slide: 1, object: '3', type: 'text', size: 20 };
    expect(resolve([text], { ...from, known }).changes.map(({ kind }) => kind)).toEqual(['edit']);
    // With other words on it than it was made with, or a chart of somebody else, it has to be told.
    const changed = structuredClone(from.snapshot);
    changed.slides[0].shapes[1].text = 'About a tenth';
    for (const other of [{ ...from, snapshot: changed, known }, from]) {
      const { refused } = resolve([{ op: 'set', slide: 1, object: '4', type: 'line' }], other);
      expect(refused[0]).toContain('make slide 1 again with rebuild');
    }
  });

  it('replaces a chart it made itself, and no other', () => {
    const bars = {
      title: 'Sales',
      layout: 'chart',
      chart: { type: 'bar', categories: ['Q1'], series: [{ name: 'Sales', values: [10] }] },
    };
    const from = readOf([[title('Sales'), shape('9', { type: 'Chart', name: 'Chart 9' })]]);
    const plan = { op: 'rebuild', slides: [1], as: [bars] };
    expect(resolve([plan], from).refused[0]).toMatch(/slide 1 has 1 chart/);
    const known = new Map([
      ['s1', { layout: 'chart' as const, chart: { type: 'column', rows: [] } }],
    ]);
    expect(resolve([plan], { ...from, known }).refused).toEqual([]);
  });

  it('makes an empty slide anew, and many at once', () => {
    const empty = resolve([{ op: 'rebuild', slides: [1], as: [risks] }], readOf([[]]));
    expect(empty.refused).toEqual([]);
    const seven = readOf(Array.from({ length: 7 }, (_, i) => [title(`T${i}`)]));
    expect(resolve([{ op: 'rebuild', slides: 'all', as: [risks] }], seven).refused).toEqual([]);
  });

  it('takes two slides that go after each other for a swap', () => {
    const five = readOf(['A', 'B', 'C', 'D', 'E'].map((name) => [title(name)]));
    const moves = (...given: object[]) =>
      only(
        'move',
        resolve(
          given.map((one) => ({ op: 'move', ...one })),
          five,
        ).changes,
      ).map(({ slideIds, afterId }) => `${slideIds} after ${afterId ?? '-'}`);
    // One after the other they would end where they were.
    expect(moves({ slides: [2], after: 3 }, { slides: [3], after: 2 })).toEqual(['s2 after s3']);
    expect(moves({ slides: [3], after: 2 }, { slides: [2], after: 3 })).toEqual(['s2 after s3']);
    // And here the fifth would stand before the third.
    expect(moves({ slides: [2], after: 5 }, { slides: [5], after: 2 })).toEqual([
      's5 after s1',
      's2 after s4',
    ]);
    expect(moves({ slides: [1], after: 4 }, { slides: [4], after: 1 })).toEqual([
      's4 after -',
      's1 after s3',
    ]);
  });

  it('moves a slide to where the request says, whatever the model counts', () => {
    const from = readOf(['One', 'Two', 'Three', 'Four', 'Five'].map((name) => [title(name)]));
    const moved = (beside: { slide: number; to: number; before: boolean }, ...given: object[]) => {
      const { changes, refused } = resolveChanges(
        given.map((one) => ({ op: 'move', ...one })),
        from,
        { context: NONE, can: ALL, beside },
      );
      return refused.length
        ? refused
        : only('move', changes).map(
            ({ slideIds, afterId }) => `${slideIds.join(' ')} after ${afterId ?? 'nothing'}`,
          );
    };
    // “After 3” was meant for “at position 3”, and changed nothing.
    const before = { slide: 4, to: 3, before: true };
    expect(moved(before, { slides: [4], after: 3 })).toEqual(['s4 after s2']);
    expect(moved(before, { slides: [4], after: 4 })).toEqual(['s4 after s2']);
    expect(moved(before, { slides: [4], after: 2 })).toEqual(['s4 after s2']);
    expect(moved({ ...before, to: 1 }, { slides: [4], after: 1 })).toEqual(['s4 after nothing']);
    const after = { slide: 2, to: 4, before: false };
    expect(moved(after, { slides: [2], after: 3 }, { slides: [3], after: 1 })).toEqual([
      's2 after s4',
    ]);
    expect(moved({ ...after, to: 1 }, { slides: [2], after: 1 })).toEqual([
      '1. move: slide 2 is there already',
    ]);
  });

  it('swaps the two slides a request names, however the model moves them', () => {
    const five = readOf(['A', 'B', 'C', 'D', 'E'].map((name) => [title(name)]));
    const swapped = (swap: [number, number], ...given: object[]) =>
      only(
        'move',
        resolveChanges(
          given.map((one) => ({ op: 'move', ...one })),
          five,
          { context: NONE, can: ALL, swap },
        ).changes,
      ).map(({ slideIds, afterId }) => `${slideIds} after ${afterId ?? '-'}`);
    // “After 2” is taken for the second place.
    expect(swapped([2, 3], { slides: [3], after: 2 })).toEqual(['s2 after s3']);
    expect(swapped([2, 3], { slides: [3], after: 1 })).toEqual(['s2 after s3']);
    // The other one has to move as well.
    expect(swapped([2, 5], { slides: [5], after: 1 })).toEqual(['s5 after s1', 's2 after s4']);
    // Something else is moved: that is no swap.
    expect(swapped([2, 3], { slides: [4], after: 1 })).toEqual(['s4 after s1']);
    // By way of copies and deletions, too, and with what else is asked for.
    const { changes } = resolveChanges(
      [
        { op: 'duplicate', slide: 3, after: 1 },
        { op: 'delete', slides: [3] },
        { op: 'add', after: 5, as: [{ title: 'Risks', layout: 'statement', subtitle: 'Rents' }] },
      ],
      five,
      { context: NONE, can: ALL, swap: [2, 3] },
    );
    expect(changes.map(({ kind }) => kind)).toEqual(['move', 'add']);
    expect(changes[0]).toMatchObject({ slideIds: ['s2'], afterId: 's3' });
  });

  it('says so when moves end where they began', () => {
    const { changes, refused } = resolve([{ op: 'move', slides: [2], after: 1 }]);
    expect(changes).toEqual([]);
    expect(refused).toEqual([
      '1. move: slide 2 is behind slide 1 already. "after":0 puts it before that',
    ]);
    // With others it can’t be told so easily, and counts as it is.
    expect(resolve([{ op: 'move', slides: [3], after: 1 }]).changes).toHaveLength(1);
  });

  it('deletes and moves slides', () => {
    const { changes } = resolve([
      { op: 'delete', slides: [2] },
      { op: 'move', slides: [3], after: 0 },
    ]);
    expect(changes.map(({ id: _id, ...one }) => one)).toEqual([
      { kind: 'delete', slideIds: ['s2'] },
      { kind: 'move', slideIds: ['s3'] },
    ]);
    const { refused } = resolve(
      [
        { op: 'delete', slides: [2] },
        { op: 'move', slides: [3], after: 1 },
      ],
      read(),
      { ...ALL, remove: false, reorder: false },
    );
    expect(refused).toHaveLength(2);
  });

  it('makes slides as they are meant, and names the one that something is wrong with', () => {
    const { changes, refused } = resolve([
      {
        op: 'add',
        after: 1,
        as: [
          { title: 'Visits', layout: 'dashboard', metrics: [{ label: 'Visits', value: '+12%' }] },
          { title: 'Plan', layout: 'process', steps: [{ title: 'Lease' }] },
        ],
      },
      { op: 'rebuild', slides: [1], as: [{ title: 'Costs', layout: 'dashboard' }] },
    ]);
    expect(only('add', changes)[0].made.slides.map(({ layout }) => layout)).toEqual([
      'metrics',
      'process',
    ]);
    expect(refused).toHaveLength(1);
    expect(refused[0]).toContain('slide “Costs”');
    // “Slide 1” would be taken for the first slide of the deck.
    expect(refused[0]).not.toMatch(/Slide 1|第 1 页/);
  });

  it('keeps in the notes what a slide made again leaves out', () => {
    const statement = { title: 'Clients are happy', layout: 'statement', notes: 'Pause here.' };
    const { changes, saved } = resolve([{ op: 'rebuild', slides: [1], as: [statement] }]);
    const [{ notes }] = only('rebuild', changes)[0].made.slides;
    expect(notes).toMatch(/^Pause here\.\n/);
    expect(notes).toContain('The client paid. Client visits rose 12%.');
    expect(saved).toBe(1);
    // Nothing is lost here.
    const whole = { title: 'Visits rose 12%', layout: 'statement' };
    const again = resolve([{ op: 'rebuild', slides: [1], as: [whole] }]);
    expect(only('rebuild', again.changes)[0].made.slides[0].notes).toBe('');
    expect(again.saved).toBe(0);
    // Words that found no place on the new slide are kept, too.
    const full = resolve([
      { op: 'add', as: [{ title: 'Seven', bullets: ['1', '2', '3', '4', '5', '6', '7'] }] },
    ]);
    expect(only('add', full.changes)[0].made.slides[0].notes).toBe('6\n7');
  });

  it('fits sizes to their boxes instead of refusing them', () => {
    const { changes, held } = resolve([{ op: 'style', slides: 'all', role: 'all', size: 60 }]);
    expect(held).toBeGreaterThan(0);
    for (const { patch } of only('edit', changes))
      expect(patch.fontSize! < 60 || patch.height! > 60).toBe(true);
  });

  it('takes each slide out once, whatever is said of it twice', () => {
    const risks = { title: 'Risks', layout: 'process', steps: [{ title: 'Rent', detail: 'Up' }] };
    const { changes, refused } = resolve([
      { op: 'rebuild', slides: [1, 3], as: [risks] },
      { op: 'delete', slides: [3] },
      { op: 'delete', slides: [2, 3] },
      { op: 'delete', slides: [2] },
      { op: 'rebuild', slides: [1], as: [risks] },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['rebuild', 'delete']);
    expect(only('delete', changes)[0].slideIds).toEqual(['s2']);
    expect(refused).toEqual([expect.stringContaining('slide 1 is made again already')]);
  });

  it('takes a change of the slide where a copy will be for one of the copy', () => {
    // Slide 2 is “Plan”, and what the model calls slide 2 is the copy of slide 1.
    const ops = [
      { op: 'duplicate', slide: 1, after: 1 },
      { op: 'set', slide: 2, object: '2', text: 'Quarter four' },
    ];
    const told = (named: number[], more: object[] = []) =>
      resolveChanges([...ops, ...more], read(), { context: NONE, can: ALL, named }).changes;
    expect(told([1])).toEqual([
      {
        id: expect.any(String),
        kind: 'copy',
        slideId: 's1',
        afterId: 's1',
        patches: [{ slideId: 's1', shapeId: '2', text: 'Quarter four' }],
      },
    ]);
    // Not when the request names slide 2, or when others change as well.
    for (const changes of [
      told([1, 2]),
      told([1], [{ op: 'set', slide: 3, object: '2', text: 'Thank you' }]),
    ]) {
      expect(only('copy', changes)[0].patches).toBeUndefined();
      expect(only('edit', changes)[0].patch.slideId).toBe('s2');
    }
  });

  it('splits a slide with a copy, though not all that is said of it changes anything', () => {
    // The copy was refused for a set without anything in it, and the text of the slide was gone.
    const from = readOf([
      [title('Cover')],
      [title('Next'), shape('3', { text: 'Decide on the budget' })],
    ]);
    const { changes, refused } = resolve(
      [
        { op: 'duplicate', slide: 2, after: 2, set: [{ object: '2' }, {}] },
        { op: 'move', slides: [3], after: 2 },
        { op: 'remove', slide: 2, objects: ['3'] },
        { op: 'set', slide: 3, object: '3', text: 'Decide on the budget' },
        { op: 'set', slide: 3, object: '2', text: 'Budget' },
      ],
      from,
    );
    expect(refused).toEqual([]);
    expect(changes.map(({ kind }) => kind)).toEqual(['edit', 'copy']);
    expect(only('edit', changes)[0].patch).toEqual({ slideId: 's2', shapeId: '3', text: '' });
    expect(only('copy', changes)).toMatchObject([
      { slideId: 's2', afterId: 's2', patches: [{ shapeId: '2', text: 'Budget' }] },
    ]);
  });

  it('takes all of a slide off it by that word, too', () => {
    for (const op of [
      { op: 'remove', slide: 2, object: 'all' },
      { op: 'remove', slides: [2], objects: ['everything'] },
    ])
      expect(resolve([op])).toMatchObject({
        changes: [{ kind: 'delete', slideIds: ['s2'] }],
        refused: [],
      });
    expect(resolve([{ op: 'remove', slides: [1, 3], object: 'all' }]).changes).toMatchObject([
      { kind: 'delete', slideIds: ['s1'] },
      { kind: 'delete', slideIds: ['s3'] },
    ]);
  });

  it('copies slides as they are, each after itself unless told otherwise', () => {
    const { changes } = resolve([
      { op: 'duplicate', slide: 2 },
      { op: 'duplicate', slides: [1, 3], after: 3 },
      { op: 'duplicate', slide: 3, after: 0 },
    ]);
    expect(changes.map(({ id: _id, ...one }) => one)).toEqual([
      { kind: 'copy', slideId: 's2', afterId: 's2' },
      { kind: 'copy', slideId: 's1', afterId: 's3' },
      { kind: 'copy', slideId: 's3', afterId: 's3' },
      { kind: 'copy', slideId: 's3' },
    ]);
    expect(resolve([{ op: 'duplicate' }]).refused[0]).toContain('name the slides');
    const { refused } = resolve([{ op: 'duplicate', slide: 2 }], read(), { ...ALL, copy: false });
    expect(refused[0]).toContain('can’t be copied');
  });

  it('changes the copy of a slide together with making it', () => {
    const { changes, refused } = resolve([
      {
        op: 'duplicate',
        slide: 2,
        after: 'end',
        set: [
          { object: '2', text: 'Plan for Berlin' },
          { object: '#3', size: 24 },
        ],
      },
      { op: 'duplicate', slide: 1, title: 'Quarter four', set: { object: '3', bold: true } },
    ]);
    expect(refused).toEqual([]);
    expect(only('copy', changes).map(({ patches }) => patches)).toEqual([
      [
        { slideId: 's2', shapeId: '2', text: 'Plan for Berlin' },
        { slideId: 's2', shapeId: '3', fontSize: 24 },
      ],
      [
        { slideId: 's1', shapeId: '2', text: 'Quarter four' },
        { slideId: 's1', shapeId: '3', bold: true },
      ],
    ]);
    // The slide itself stays as it is.
    expect(only('edit', changes)).toEqual([]);
    // A number that only the copy will have is the copy.
    const later = resolve([
      { op: 'set', slide: 5, object: '2', text: 'Second' },
      { op: 'duplicate', slide: 2, after: 'end' },
      { op: 'duplicate', slide: 1, after: 3 },
      { op: 'set', slide: 4, object: '2', text: 'First' },
      { op: 'set', slide: 6, object: '2', text: 'Third' },
    ]);
    expect(only('copy', later.changes).map(({ slideId, patches }) => [slideId, patches])).toEqual([
      ['s2', [{ slideId: 's2', shapeId: '2', text: 'First' }]],
      ['s1', [{ slideId: 's1', shapeId: '2', text: 'Second' }]],
    ]);
    expect(later.refused).toEqual([expect.stringContaining('there is no slide 6')]);
    const wrong = resolve([
      { op: 'duplicate', slide: 2, set: [{ object: '9', text: 'x' }] },
      { op: 'duplicate', slides: [1, 2], set: [{ object: '2', text: 'x' }] },
    ]);
    expect(wrong.changes).toEqual([]);
    expect(wrong.refused).toEqual([
      expect.stringContaining('slide 2 has no object 9'),
      expect.stringContaining('one slide at a time'),
    ]);
  });

  it('hands a whole new deck to the deck builder', () => {
    const { deck, changes } = resolve([
      { op: 'deck', pages: 12, brief: 'Our results for the board' },
    ]);
    expect(deck).toEqual({ pages: 12, brief: 'Our results for the board' });
    expect(changes).toEqual([]);
  });
});
