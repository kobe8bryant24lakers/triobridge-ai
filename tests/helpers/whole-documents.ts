// What both helpers of the separate window have to do with a whole document, whatever system they
// are for: what they read is what a document in memory has, and every step does to it what it does
// to that one.
import { describe, expect, it } from 'vitest';
import { applyChanges, takeBack } from '../../src/agent/doc/apply';
import { resolveChanges } from '../../src/agent/doc/changes';
import { readDocument } from '../../src/agent/doc/read';
import type { Given, MemoryDocument } from '../../src/document/memory';
import {
  HAS_OBJECTS,
  LOCKED,
  OTHER_DOCUMENT,
  PARAGRAPH_CHANGED,
} from '../../src/document/messages';
import type {
  DocumentAccess,
  DocumentInfo,
  NewParagraph,
  Step,
  StyleKey,
} from '../../src/document/types';
import { carry, documentWith } from './document';
import { documentOf, operationsOn, random } from './random-document';
import type { WordStandIn } from './word-standin';

export const long =
  'The Supplier delivers the goods within 14 days of the order, and the Customer pays them within 30 days of the invoice.';
export const plan = (): Given[] => [
  { text: 'Operating plan', style: 'title' },
  '# Goals',
  {
    parts: [{ text: 'We open ' }, { text: 'two shops', look: { bold: true } }, { text: ' soon.' }],
  },
  '- North by May',
  '- South by June',
  '1. First',
  '1. Second',
  long,
  [
    ['Item', 'Owner'],
    ['Rent', 'Ann'],
    ['Staff', 'Ben'],
  ],
  { text: 'Said by Ann.', style: 'quote' },
  'The end.',
];
/** What can be held against each other: a style has another name where Word gives a constant. */
/** An item of a list has a style of its own in Word, and no two programs draw the same bullets. */
export const told = ({ paragraphs }: DocumentInfo) =>
  paragraphs.map(({ text, key, level, cell, item, tracked }) => ({
    ...{ text, key: item ? undefined : key, level, cell, tracked },
    item: item && {
      ...{ depth: item.depth, ordered: item.ordered },
      sign: item.ordered ? item.sign : undefined,
    },
  }));
export const textsIn = ({ paragraphs }: DocumentInfo) => paragraphs.map(({ text }) => text);
/** The same with their looks. Right before a table or behind it an empty paragraph may stay. */
function shownIn(info: DocumentInfo) {
  const all = told(info).map(({ tracked: _, ...one }, i) => ({
    ...{ ...one, look: info.paragraphs[i].look },
  }));
  return all.filter(({ text, cell }, i) => text || cell || (all[i + 1] && !all[i + 1].cell));
}
export async function done(access: DocumentAccess, steps: Step[], track = false) {
  const { replies, failed } = await access.run(steps, 'word', track);
  expect(failed).toBeUndefined();
  return replies;
}

/** Steps that do every kind of thing there is, one after the other, by where a text is by then. */
export const everything: ((at: (text: string) => number) => Step)[] = [
  () => ({
    ...{ do: 'add', at: 1, side: 'after', was: 'Operating plan' },
    paragraphs: [
      { parts: [{ text: 'Summary' }], style: { key: 'heading 1' } },
      {
        parts: [
          { text: 'Two ' },
          { text: 'new', look: { bold: true } },
          { text: ' shops, see ' },
          { text: 'here', link: 'https://x.test/' },
          { text: '.' },
        ],
        style: { key: 'normal' },
        look: { font: 'Calibri', size: 11, align: 'justify' },
      },
      { parts: [{ text: 'North' }], style: { key: 'normal' }, item: { depth: 0, ordered: false } },
      { parts: [{ text: 'Kiel' }], style: { key: 'normal' }, item: { depth: 1, ordered: false } },
      { parts: [{ text: 'One' }], style: { key: 'normal' }, item: { depth: 0, ordered: true } },
    ],
  }),
  (at) => ({
    ...{ do: 'words', at: at('We open two shops soon.'), was: 'We open two shops soon.' },
    edits: [{ from: 8, to: 11, text: 'three' }],
  }),
  (at) => ({
    ...{ do: 'dress', at: at('We open three shops soon.'), was: 'We open three shops soon.' },
    style: { key: 'heading 2' },
  }),
  (at) => ({
    ...{ do: 'dress', at: at('We open three shops soon.'), was: 'We open three shops soon.' },
    ...{ part: { from: 3, to: 7 }, look: { italic: true, highlight: 'yellow' } },
  }),
  (at) => ({
    ...{ do: 'dress', at: at('North by May'), was: 'North by May' },
    item: { depth: 0, ordered: true, first: true },
  }),
  (at) => ({ do: 'dress', at: at('South by June'), was: 'South by June', item: null }),
  (at) => ({
    ...{ do: 'dress', at: at(long), was: long },
    look: { size: 12, color: '#C00000', before: 6, line: 1.5 },
  }),
  (at) => ({
    ...{ do: 'move', at: at('First'), was: ['First', 'Second'] },
    ...{ to: at('Goals'), side: 'before', beside: 'Goals' },
  }),
  (at) => ({
    ...{ do: 'addTable', at: at('Goals'), side: 'after', was: 'Goals' },
    rows: [
      ['a', 'b'],
      ['1', '2'],
    ],
  }),
  (at) => ({
    ...{ do: 'add', at: at('Owner'), side: 'before', was: 'Owner' },
    paragraphs: [{ parts: [{ text: 'Before the table.' }], style: { key: 'normal' } }],
  }),
  (at) => ({
    ...{ do: 'add', at: at('Owner'), side: 'after', was: 'Owner' },
    paragraphs: [
      { parts: [{ text: 'After it.' }], style: { key: 'quote' } },
      { parts: [{ text: '' }], style: { key: 'normal' } },
    ],
  }),
  () => ({ do: 'addRows', table: 2, at: 3, side: 'after', rows: [['Power', 'Eve']] }),
  () => ({
    do: 'addRows',
    table: 1,
    at: 1,
    side: 'before',
    rows: [
      ['x', ''],
      ['', 'y'],
    ],
  }),
  () => ({ do: 'removeRows', table: 2, at: 2, count: 1 }),
  () => ({ do: 'addColumn', table: 1, at: 1, side: 'before', cells: ['z', '0', '1', '2'] }),
  () => ({ do: 'removeColumn', table: 1, at: 3 }),
  (at) => ({ do: 'comment', at: at(long), was: long, part: { from: 4, to: 12 }, text: 'Who?' }),
  (at) => ({ do: 'remove', at: at('Goals'), was: ['Goals'] }),
  (at) => ({
    ...{ do: 'move', at: at('Item'), was: ['Item', 'Owner', 'Staff', 'Ben', 'Power', 'Eve'] },
    ...{ to: at('Summary'), side: 'before', beside: 'Summary' },
  }),
  () => ({ do: 'removeTable', table: 2 }),
  (at) => ({ do: 'remove', at: at('Said by Ann.'), was: ['Said by Ann.', 'The end.'] }),
];

interface Suite<Unknowns> {
  name: string;
  /** What isn't documented about the real Word is tried in several ways. */
  ways: [string, Unknowns][];
  open: (
    given: Given[] | MemoryDocument,
    unknowns?: Unknowns,
  ) => { word: WordStandIn; access: DocumentAccess };
  /** Somebody who hasn't been in it, and believes nothing about it. */
  anew: (word: WordStandIn) => DocumentAccess;
  other: { name: string; full: string };
}
export function wholeDocuments<Unknowns>({ name, ways, open, anew, other }: Suite<Unknowns>) {
  describe(`a document in ${name}`, () => {
    it.each(ways)('is read (%s)', async (_, unknowns) => {
      const doc = documentWith(plan(), { author: 'Ben' });
      await carry(doc, [
        {
          ...{ do: 'comment', at: 3, was: 'We open two shops soon.', text: 'Two?' },
          part: { from: 8, to: 17 },
        },
        { do: 'words', at: 8, was: long, edits: [{ from: 39, to: 41, text: '21' }] },
        { do: 'remove', at: 7, was: ['Second'] },
        { do: 'removeRows', table: 1, at: 2, count: 1 },
      ]);
      await carry(doc, [{ do: 'reply', id: doc.info().comments[0].id, text: 'North and South.' }]);
      const { word, access } = open(doc, unknowns);
      word.header = 'Confidential';
      const own = await access.overview();
      const wanted = doc.info();
      expect(told(own)).toEqual(told(wanted));
      expect(own.paragraphs.map(({ look }) => look)).toEqual(
        wanted.paragraphs.map(({ look }) => look),
      );
      expect(own.paragraphs.map(({ item }) => item?.sign)).toEqual(
        wanted.paragraphs.map(({ item }) => item?.sign),
      );
      expect(own).toMatchObject({
        name: 'Lease.docx',
        tables: [{ rows: 2, columns: 2, header: true }],
        comments: [
          {
            ...{ at: 3, on: 'two shops', text: 'Two?', author: 'Ben' },
            replies: [{ author: 'Ben', text: 'North and South.' }],
          },
        ],
        ...{ tracking: false, besides: { headers: true } },
      });
      expect(own.tracked).toBeGreaterThan(3);
    });

    it.each(ways)('tells what is selected (%s)', async (_, unknowns) => {
      const doc = documentWith(['One two.', 'Three.', 'Four five.']);
      await carry(doc, [
        { do: 'words', at: 1, was: 'One two.', edits: [{ from: 0, to: 3, text: 'A' }] },
        { do: 'remove', at: 2, was: ['Three.'] },
      ]);
      const { word, access } = open(doc, unknowns);
      // Deleted words before it count for Word, and not for the reader.
      const from = word.chars.findIndex(({ c }) => c === 't');
      const to = word.chars.map(({ c }) => c).lastIndexOf('f');
      word.selected = { start: from, end: to };
      expect((await access.overview()).selected).toEqual({
        from: { at: 1, offset: 2 },
        to: { at: 2, offset: 5 },
      });
      word.story = 'primary header story';
      expect((await access.overview()).selected).toBeUndefined();
    });

    it('is the one in front, and can be changed', async () => {
      const { word, access } = open(['One.']);
      const step: Step = { do: 'remove', at: 1, was: ['One.'] };
      word.readOnly = true;
      expect((await access.overview()).locked).toBe(true);
      expect(await access.run([step], 'word', true)).toEqual({ replies: [], failed: LOCKED });
      word.readOnly = false;
      word.protection = 'allow only reading';
      expect(await access.run([step], 'word', true)).toEqual({ replies: [], failed: LOCKED });
      word.protection = 'allow only revisions';
      expect((await access.overview()).locked).toBeUndefined();
      word.others = [other];
      word.front = 1;
      expect(await access.run([], 'word', true)).toEqual({ replies: [], failed: OTHER_DOCUMENT });
    });

    it.each(ways)('keeps footnotes and links whole (%s)', async (_, unknowns) => {
      const parts = [
        ...[{ text: 'We open two' }, { text: '', object: true }, { text: ' shops, see ' }],
        ...[{ text: 'here', link: 'https://x.test/' }, { text: ' and there.' }],
      ];
      const { word, access } = open([{ parts }, 'Other.'], unknowns);
      const was = 'We open two shops, see here and there.';
      expect(textsIn(await access.overview())).toEqual([was, 'Other.']);
      const words = (edits: { from: number; to: number; text: string }[]): Step => ({
        ...{ do: 'words', at: 1, was, edits },
      });
      expect(
        await access.run(
          [
            { do: 'words', at: 2, was: 'Other.', edits: [{ from: 0, to: 5, text: 'Another' }] },
            words([{ from: 3, to: 17, text: 'x' }]),
          ],
          'word',
          true,
        ),
      ).toEqual({ replies: [{}], failed: HAS_OBJECTS });
      await done(access, [
        words([
          { from: 8, to: 11, text: 'three' },
          { from: 11, to: 11, text: ' new' },
          { from: 12, to: 17, text: 'stores' },
          { from: 28, to: 31, text: 'or' },
        ]),
      ]);
      expect(textsIn(await access.overview())).toEqual([
        ...['We open three new stores, see here or there.', 'Another.'],
      ]);
      expect(word.chars.filter(({ code }) => code === 'begin')).toHaveLength(1);
      expect(word.chars.filter(({ look, c }) => look && /[\u0002/]/.test(c))).not.toHaveLength(0);
    });

    it('stops at what isn’t there any more, and says what is done', async () => {
      const { word, access } = open(['One.', 'Two.', 'Three.']);
      const change = (at: number, was: string): Step => ({
        ...{ do: 'words', at, was, edits: [{ from: 0, to: 1, text: 'X' }] },
      });
      const all = [change(1, 'One.'), change(2, 'Zwei.'), change(3, 'Three.')];
      expect(await access.run(all, 'word', false)).toEqual({
        ...{ replies: [{}], failed: PARAGRAPH_CHANGED },
      });
      expect(await access.run([change(9, 'x')], 'word', false)).toEqual({
        ...{ replies: [], failed: PARAGRAPH_CHANGED },
      });
      expect(textsIn(await access.overview())).toEqual(['Xne.', 'Two.', 'Three.']);
      expect(word.tracking).toBe(false);
    });

    it('puts Track Changes back as it was', async () => {
      const { word, access } = open(documentWith(['One.'], { tracking: true }));
      await done(access, [
        { do: 'words', at: 1, was: 'One.', edits: [{ from: 0, to: 3, text: 'Two' }] },
      ]);
      expect([word.markup(), word.tracking]).toEqual([['Two.'], true]);
    });

    const listed = (text: string, depth: number, ordered = true): NewParagraph => ({
      ...{ parts: [{ text }], style: { key: 'normal' }, item: { depth, ordered } },
    });
    const items = ({ paragraphs }: DocumentInfo) =>
      paragraphs.map(({ text, item }) => (item?.ordered ? `${item.sign} ${text}` : text));
    it('counts a list on, and begins another one at one', async () => {
      const steps: Step[] = [
        {
          ...{ do: 'add', at: 1, side: 'after', was: 'Plan' },
          paragraphs: [listed('Rent', 0), listed('Find', 1), listed('Sign', 2), listed('Hire', 0)],
        },
        { do: 'add', at: 5, side: 'after', was: 'Hire', paragraphs: [listed('Open', 0)] },
        { do: 'add', at: 7, side: 'after', was: 'The end.', paragraphs: [listed('Then', 0)] },
        { do: 'dress', at: 5, was: 'Hire', item: { depth: 1, ordered: true } },
        { do: 'dress', at: 4, was: 'Sign', item: { depth: 0, ordered: true } },
        { do: 'dress', at: 6, was: 'Open', item: { depth: 0, ordered: true, first: true } },
      ];
      const { access } = open(['Plan', 'The end.']);
      const doc = documentWith(['Plan', 'The end.']);
      for (const step of steps) {
        await done(access, [step]);
        await carry(doc, [step], false);
        expect(items(await access.overview()), JSON.stringify(step)).toEqual(items(doc.info()));
      }
      expect(items(doc.info())).toEqual([
        ...['Plan', '1. Rent', 'a. Find', '2. Sign', 'a. Hire', '1. Open', 'The end.', '1. Then'],
      ]);
    });
    it('puts paragraphs back into the list they were in, one by one', async () => {
      const { access } = open(['Plan', 'The end.']);
      const texts = ['Plan', 'Rent', 'Hire', 'Open'];
      const style = { name: 'List Paragraph' };
      const steps = texts.slice(1).map((text, i): Step => ({
        ...{ do: 'add', at: i + 1, side: 'after', was: texts[i] },
        paragraphs: [{ ...listed(text, i === 1 ? 1 : 0), style }],
      }));
      await done(access, steps);
      expect(items(await access.overview())).toEqual([
        ...['Plan', '1. Rent', 'a. Hire', '2. Open', 'The end.'],
      ]);
    });
    it('puts bullets below bullets, and knows them again', async () => {
      const { access } = open(['Plan', 'The end.']);
      const paragraphs = [0, 1, 1, 0, 1].map((depth, i) => listed(`Point ${i}`, depth, false));
      await done(access, [{ do: 'add', at: 1, side: 'after', was: 'Plan', paragraphs }]);
      const more = [listed('Point 5', 1, false)];
      await done(access, [{ do: 'add', at: 6, side: 'after', was: 'Point 4', paragraphs: more }]);
      const own = await access.overview();
      expect(own.paragraphs.flatMap(({ item }) => item ?? [])).toMatchObject(
        [0, 1, 1, 0, 1, 1].map((depth) => ({ depth, ordered: false })),
      );
    });
    it('puts bullets below numbers, and counts on behind them', async () => {
      const { word, access } = open(['Plan', 'The end.']);
      const paragraphs = [
        ...[listed('Rent', 0), listed('Find', 1, false), listed('Sign', 1, false)],
        listed('Hire', 0),
      ];
      await done(access, [{ do: 'add', at: 1, side: 'after', was: 'Plan', paragraphs }]);
      for (const one of [access, anew(word)]) {
        const own = (await one.overview()).paragraphs.slice(1, 5);
        expect(own.map(({ item }) => [item?.depth, item?.ordered])).toEqual([
          ...[
            [0, true],
            [1, false],
            [1, false],
            [0, true],
          ],
        ]);
      }
    });
    it('gives the first item no level, but the others', async () => {
      const { access } = open(['Plan', 'The end.']);
      const paragraphs = [listed('One', 1), listed('Two', 1), listed('Three', 0)];
      await done(access, [{ do: 'add', at: 1, side: 'after', was: 'Plan', paragraphs }]);
      expect(items(await access.overview()).slice(1, 4)).toEqual(
        name === 'Word for Mac'
          ? ['1. One', 'a. Two', '2. Three']
          : ['a. One', 'b. Two', '1. Three'],
      );
    });
    it('takes the next one of the styles for lists, which have one level each', async () => {
      const { access } = open([
        { text: 'One', style: 'List Bullet' },
        { text: 'Two', style: 'List Bullet' },
      ]);
      await done(access, [{ do: 'dress', at: 2, was: 'Two', item: { depth: 1, ordered: false } }]);
      const { paragraphs } = await access.overview();
      expect(paragraphs.map(({ style }) => style)).toEqual(['List Bullet', 'List Bullet 2']);
      expect(paragraphs.map(({ item }) => item?.depth)).toEqual([0, 1]);
      await done(access, [{ do: 'dress', at: 2, was: 'Two', item: { depth: 0, ordered: false } }]);
      expect((await access.overview()).paragraphs[1]).toMatchObject({
        ...{ style: 'List Bullet', item: { depth: 0 } },
      });
    });
    it('takes a list away with the style that is given to an item', async () => {
      const given: Given[] = ['Plan', '- North', '- South'];
      const { access } = open(given);
      const doc = documentWith(given);
      const step: Step = { do: 'dress', at: 2, was: 'North', style: { key: 'quote' } };
      await done(access, [step]);
      await carry(doc, [step], false);
      expect(told(await access.overview())).toEqual(told(doc.info()));
      expect(doc.info().paragraphs[1].item).toBeUndefined();
    });
    it('makes a table whose cells are plain text, and like the others', async () => {
      const given: Given[] = [{ text: 'Said by Ann.', style: 'quote' }, [['a', 'b']], 'The end.'];
      const { word, access } = open(given);
      const rows = [['x', 'y']];
      const place = { at: 1, side: 'after', was: 'Said by Ann.' } as const;
      await done(access, [{ do: 'addTable', ...place, rows }]);
      const at = (await access.overview()).paragraphs.length;
      await done(access, [{ do: 'addTable', at, side: 'after', was: 'The end.', rows }]);
      const { paragraphs } = await access.overview();
      const cells = paragraphs.filter(({ cell }) => cell);
      expect(cells.map(({ key }) => key)).toEqual(Array(6).fill('normal'));
      expect(word.tables().map(({ table }) => table.style)).toEqual(Array(3).fill('Table Grid'));
    });

    it.each([true, false])(
      'ends with a plain paragraph behind a table (tracked: %s)',
      async (track) => {
        const title: Given = { text: 'One', style: 'title' };
        const rows = [['a', 'b']];
        const table: Step = { do: 'addTable', at: 1, side: 'after', was: 'One', rows };
        const goes: Step = { do: 'remove', at: 2, was: ['Two', ''] };
        for (const [given, ...steps] of [
          [[title], table],
          [[title, 'Two', ''], goes, table],
        ] as [Given[], ...Step[]][]) {
          const { access } = open(given);
          await done(access, steps, track);
          const { length: count } = (await access.overview()).paragraphs;
          const accept = { do: 'settle', how: 'accept' } as const;
          await done(access, [
            { ...accept, at: count + 1, count: 0 },
            { ...accept, at: 1, count },
            { ...accept, at: 1, count: 0 },
          ]);
          const { paragraphs } = await access.overview();
          expect(paragraphs.map(({ text, key }) => [text, key])).toEqual([
            ['One', 'title'],
            ['a', 'normal'],
            ['b', 'normal'],
            ['', 'normal'],
          ]);
        }
      },
    );
    it('puts new columns where they are wanted, one after the other', async () => {
      const { access } = open([
        [
          ['a', 'b', 'c'],
          ['1', '2', '3'],
        ],
        'The end.',
      ]);
      const columns = async () => {
        const { paragraphs } = await access.overview();
        return paragraphs.flatMap(({ text, cell }) => (cell?.row === 1 ? [text] : []));
      };
      const add = (at: number, side: 'before' | 'after', name: string): Step => ({
        ...{ do: 'addColumn', table: 1, at, side, cells: [name, ''] },
      });
      await done(access, [add(3, 'after', 'd'), add(2, 'after', 'x'), add(1, 'before', 'y')]);
      expect(await columns()).toEqual(['y', 'a', 'b', 'x', 'c', 'd']);
      await done(access, [add(5, 'before', 'z')]);
      expect(await columns()).toEqual(['y', 'a', 'b', 'x', 'z', 'c', 'd']);
    });
    it('gives new rows the look of the others, and not that of the heading', async () => {
      const given: Given[] = [[['Item'], ['Rent']], 'Text.', [['Name']], 'The end.'];
      const { access } = open(given);
      const bold = (at: number, was: string): Step => ({
        do: 'dress',
        at,
        was,
        look: { bold: true },
      });
      await done(access, [bold(1, 'Item'), bold(4, 'Name')]);
      await done(access, [
        { do: 'addRows', table: 1, at: 1, side: 'after', rows: [['Power']] },
        { do: 'addRows', table: 2, at: 1, side: 'after', rows: [['Ann']] },
      ]);
      const { paragraphs } = await access.overview();
      expect(paragraphs.map(({ text, look }) => [text, look.bold])).toEqual([
        ...[
          ['Item', true],
          ['Power', false],
          ['Rent', false],
          ['Text.', false],
        ],
        ...[
          ['Name', true],
          ['Ann', false],
          ['The end.', false],
        ],
      ]);
    });
    it('brings back what was deleted behind something new', async () => {
      const given: Given[] = ['One', '# Goals', 'Two', [['a']], 'Three', ''];
      const { word, access } = open(given);
      const doc = documentWith(given);
      const parts = [{ text: 'New.' }];
      const add: Step = {
        ...{ do: 'add', at: 1, side: 'after', was: 'One' },
        paragraphs: [{ parts, style: { key: 'quote' } }],
      };
      for (const step of [
        add,
        { do: 'remove', at: 3, was: ['Goals', 'Two'] },
        { do: 'remove', at: 4, was: ['Three', ''] },
      ] as Step[]) {
        await done(access, [step], true);
        await carry(doc, [step], true);
        const now = await anew(word).overview();
        expect(textsIn(now), JSON.stringify(step)).toEqual(textsIn(doc.info()));
      }
      expect(textsIn(doc.info())).toEqual(['One', 'New.', 'a']);
      const { length } = (await access.overview()).paragraphs;
      // Not all of it: the new one stays.
      await done(access, [
        { do: 'settle', at: length + 1, count: 0, how: 'reject' },
        { do: 'settle', at: 3, count: 0, how: 'reject' },
      ]);
      const back = await access.overview();
      expect(textsIn(back)).toEqual(['One', 'New.', 'Goals', 'Two', 'a', 'Three', '']);
      expect(back.paragraphs.map(({ key }) => key)).toEqual([
        ...['normal', 'quote', 'heading 1', 'normal', 'normal', 'normal', 'normal'],
      ]);
    });
    it.each([
      ['two bullets', [false, false], [0, 0]],
      ['a bullet', [false], [0]],
      ['two numbers', [true, true], [0, 0]],
      ['a number', [true], [0]],
      ['bullets below a bullet', [false, false, false], [0, 1, 1]],
    ])('writes %s at the end, where a table was deleted', async (_, kinds, depths) => {
      const given: Given[] = ['One', '# Goals', 'Two', [['a']], 'Three', ''];
      const { word, access } = open(given);
      const doc = documentWith(given);
      const paragraphs = kinds.map((ordered, i) => ({
        ...{ parts: [{ text: `Item ${i + 1}` }], style: { key: 'normal' as const } },
        item: { depth: depths[i], ordered },
      }));
      for (const step of [
        { do: 'removeTable', table: 1 },
        { do: 'remove', at: 2, was: ['Goals', 'Two', 'Three', ''] },
        { do: 'add', at: 1, side: 'after', was: 'One', paragraphs },
      ] as Step[]) {
        await done(access, [step], true);
        await carry(doc, [step], true);
      }
      const items = (info: DocumentInfo) =>
        info.paragraphs.map(({ text, item }) => [text, item && [item.depth, item.ordered]]);
      expect(items(await access.overview())).toEqual(items(doc.info()));
      expect(items(await anew(word).overview())).toEqual(items(doc.info()));
    });
    it.each(ways)('looks as it was shown once all of it is accepted (%s)', async (_, unknowns) => {
      const title: Given = { text: 'One', style: 'title' };
      const goes = (at: number, ...was: string[]): Step => ({ do: 'remove', at, was });
      const text = (words: string, key: StyleKey = 'normal') => ({
        ...{ parts: [{ text: words }], style: { key } },
      });
      const item = (words: string, ordered: boolean, depth = 0) => ({
        ...{ ...text(words), item: { depth, ordered } },
      });
      const cuts: [Given[], Step[]][] = [
        [[title, '# Goals', 'Two', ''], [goes(2, 'Goals', 'Two', '')]],
        [[title, '# Goals', 'Two'], [goes(2, 'Goals', 'Two')]],
        [['Zero', title, '', ''], [goes(3, '', '')]],
        [['1. Zero', '1. One', 'Two', ''], [goes(3, 'Two', '')]],
        [['1. Zero', '1. One', '# Goals', 'Two'], [goes(3, 'Goals', 'Two')]],
        [
          [title, 'Two', [['a']], 'Three', ''],
          [{ do: 'removeTable', table: 1 }, goes(2, 'Two', 'Three', '')],
        ],
      ];
      const nexts: ((at: number) => Step[])[] = [
        () => [],
        (at) => [
          {
            ...{ do: 'add', at, side: 'after', was: 'One' },
            paragraphs: [text('A.'), item('B', false), item('C', false)],
          },
        ],
        (at) => [
          {
            ...{ do: 'add', at, side: 'after', was: 'One' },
            paragraphs: [item('A', true), item('B', true, 1), text('C', 'quote')],
          },
          { do: 'words', at: at + 1, was: 'A', edits: [{ from: 0, to: 1, text: 'Ab' }] },
          { do: 'dress', at: at + 3, was: 'C', style: { key: 'heading 2' } },
        ],
        (at) => [
          { ...{ do: 'add', at, side: 'after', was: 'One' }, paragraphs: [text('A.')] },
          { ...{ do: 'add', at, side: 'after', was: 'One' }, paragraphs: [text('B.', 'quote')] },
          goes(at + 2, 'A.'),
        ],
        (at) => [
          { ...{ do: 'addTable', at, side: 'after', was: 'One' }, rows: [['x', 'y']] },
          { ...{ do: 'add', at: at + 2, side: 'after', was: 'y' }, paragraphs: [text('A.')] },
        ],
        (at) => [
          { do: 'dress', at, was: 'One', style: { key: 'heading 1' }, look: { align: 'center' } },
        ],
        (at) =>
          at === 1 ? [] : [{ do: 'move', at, was: ['One'], to: 1, side: 'before', beside: 'Zero' }],
      ];
      for (const [given, cut] of cuts)
        for (const next of nexts) {
          const at = given[0] === title ? 1 : 2;
          const steps = [...cut, ...next(at)];
          const said = JSON.stringify([given, ...steps]);
          const doc = documentWith(given);
          const { access } = open(given, unknowns);
          const before = await access.overview();
          for (const step of steps) {
            await done(access, [step], true);
            await carry(doc, [step], true);
          }
          const kinds = (info: DocumentInfo) => shownIn(info).map(({ look: __, ...one }) => one);
          const shown = await access.overview();
          expect(kinds(shown), said).toEqual(kinds(doc.info()));
          const all = (how: 'accept' | 'reject', { paragraphs: { length } }: DocumentInfo) =>
            [
              { at: length + 1, count: 0 },
              { at: 1, count: length },
              { at: 1, count: 0 },
            ].map((one): Step => ({ do: 'settle', how, ...one }));
          await done(access, all('accept', shown));
          const accepted = await access.overview();
          expect(shownIn(accepted), said).toEqual(shownIn(shown));
          expect(accepted.tracked).toBe(0);
          // And as it was, if it isn't.
          const again = open(given, unknowns).access;
          for (const step of steps) await done(again, [step], true);
          await done(again, all('reject', shown));
          expect(shownIn(await again.overview()), said).toEqual(shownIn(before));
        }
    });
    it.each(ways)('keeps words apart when the table behind them goes (%s)', async (_, unknowns) => {
      const goes: Step[] = [
        { do: 'remove', at: 2, was: ['Two'] },
        { do: 'removeTable', table: 1 },
      ];
      const added: Step = { do: 'addTable', at: 2, side: 'after', was: 'Two', rows: [['a']] };
      for (const [given, steps] of [
        [['# One', 'Two', [['a']], 'Three', '# Four'], goes],
        // A new one really goes.
        [
          ['# One', 'Two', 'Three', '# Four'],
          [added, ...goes],
        ],
        // And so do the words with the mark that ends them by then.
        [
          ['# One', 'Two', 'Three', '# Four', 'Five'],
          [added, ...goes, { do: 'remove', at: 1, was: ['One'] }],
        ],
        [
          ['# One', 'Two', 'Three', '# Four'],
          [
            added,
            ...goes,
            { ...{ do: 'move', at: 1, was: ['One'], to: 3 }, side: 'before', beside: 'Four' },
          ],
        ],
      ] as [Given[], Step[]][]) {
        const doc = documentWith(given);
        const { word, access } = open(given, unknowns);
        const before = await access.overview();
        for (const step of steps) {
          await done(access, [step], true);
          await carry(doc, [step], true);
        }
        const plain = (info: DocumentInfo) => told(info).map(({ tracked: __, ...one }) => one);
        const shown = await access.overview();
        expect(plain(shown)).toEqual(plain(doc.info()));
        expect(plain(await anew(word).overview())).toEqual(plain(shown));
        const all = (how: 'accept' | 'reject') =>
          [
            { at: 4, count: 0 },
            { at: 1, count: 3 },
            { at: 1, count: 0 },
          ].map((one): Step => ({ do: 'settle', how, ...one }));
        await done(access, all('accept'));
        expect(shownIn(await access.overview())).toEqual(shownIn(shown));
        const again = open(given, unknowns).access;
        await done(again, steps, true);
        await done(again, all('reject'));
        expect(plain(await again.overview())).toEqual(plain(before));
      }
    });
    it.each(ways)('takes out what was new at the end (%s)', async (_, unknowns) => {
      const text = (words: string, key: StyleKey = 'normal') => ({
        ...{ parts: [{ text: words }], style: { key } },
      });
      const goes = (at: number, ...was: string[]): Step => ({ do: 'remove', at, was });
      const adds: Step = {
        ...{ do: 'add', at: 1, side: 'after', was: 'One' },
        paragraphs: [text('A.', 'quote'), text('B.', 'heading 1')],
      };
      const title: Given = { text: 'One', style: 'title' };
      for (const [given, ...steps] of [
        [[title], adds, goes(3, 'B.')],
        [[title], adds, goes(2, 'A.', 'B.')],
        [[title, 'Two', 'Three'], goes(2, 'Two', 'Three'), adds, goes(3, 'B.')],
        [[title, 'Two', ''], goes(2, 'Two', ''), adds, goes(2, 'A.', 'B.')],
        [[title, 'Two', ''], goes(2, 'Two', ''), adds, goes(3, 'B.'), goes(2, 'A.')],
        [[title, 'Two', ''], adds, goes(3, 'B.')],
      ] as [Given[], ...Step[]][]) {
        const doc = documentWith(given);
        const { word, access } = open(given, unknowns);
        const before = await access.overview();
        const plain = (info: DocumentInfo) => told(info).map(({ tracked: __, ...one }) => one);
        for (const step of steps) {
          await done(access, [step], true);
          await carry(doc, [step], true);
          expect(plain(await access.overview()), JSON.stringify(steps)).toEqual(plain(doc.info()));
          expect(plain(await anew(word).overview())).toEqual(plain(doc.info()));
        }
        const { length: count } = doc.info().paragraphs;
        const back = { do: 'settle', how: 'reject' } as const;
        await done(access, [
          { ...back, at: count + 1, count: 0 },
          { ...back, at: 1, count },
          { ...back, at: 1, count: 0 },
        ]);
        expect(plain(await access.overview()), JSON.stringify(steps)).toEqual(plain(before));
      }
    });
    it('makes an item of the last words before a table that was deleted', async () => {
      const given: Given[] = ['One', 'Two', 'Three', [['a']], 'Four'];
      for (const ordered of [false, true]) {
        const { word, access } = open(given);
        await done(
          access,
          [
            { do: 'removeTable', table: 1 },
            { do: 'remove', at: 3, was: ['Three', 'Four'] },
            { do: 'dress', at: 2, was: 'Two', item: { depth: 0, ordered } },
          ],
          true,
        );
        for (const own of [access, anew(word)]) {
          const { paragraphs } = await own.overview();
          expect(paragraphs.map(({ text, item }) => [text, item?.ordered])).toEqual([
            ['One', undefined],
            ['Two', ordered],
          ]);
        }
      }
    });
    it('takes an empty paragraph out behind one that a tracked change has deleted', async () => {
      const { word, access } = open(['One', '', 'Two', '']);
      await done(access, [{ do: 'remove', at: 3, was: ['Two'] }], true);
      expect(textsIn(await access.overview())).toEqual(['One', '', '']);
      await done(access, [{ do: 'remove', at: 3, was: [''] }]);
      const now = await anew(word).overview();
      expect([textsIn(now), now.tracked]).toEqual([['One', ''], 1]);
    });
    it.each([true, false])('takes out a paragraph before a table (tracked: %s)', async (track) => {
      const cases: [Given[], number, string[]][] = [
        [['One', '# Goals', [['a']], 'End.'], 2, ['Goals']],
        [['One', '# Goals', 'Two', [['a']], 'End.'], 2, ['Goals', 'Two']],
        [['Goals', [['a']], 'End.'], 1, ['Goals']],
        [[[['a']], 'Goals', [['b']], 'End.'], 2, ['Goals']],
        [['One', '', [['a']], 'End.'], 2, ['']],
        [['One', '# Goals', 'Two', ''], 2, ['Goals', 'Two', '']],
        [['One', '# Goals', 'Two'], 2, ['Goals', 'Two']],
      ];
      for (const [given, at, was] of cases) {
        const { word, access } = open(given);
        const doc = documentWith(given);
        const before = await access.overview();
        const step: Step = { do: 'remove', at, was };
        await done(access, [step], track);
        await carry(doc, [step], track);
        const now = await access.overview();
        const plain = (info: DocumentInfo) => told(info).map(({ tracked: _, ...one }) => one);
        expect(plain(now), JSON.stringify(given)).toEqual(plain(doc.info()));
        expect(plain(await anew(word).overview())).toEqual(plain(now));
        if (!track) continue;
        const { length: count } = now.paragraphs;
        const back = { do: 'settle', how: 'reject' } as const;
        await done(access, [
          { ...back, at: count + 1, count: 0 },
          { ...back, at: 1, count },
          { ...back, at: 1, count: 0 },
        ]);
        expect(plain(await access.overview()), JSON.stringify(given)).toEqual(plain(before));
      }
    });

    it('reads the text as it is by now, whatever Word shows of it', async () => {
      const { word, access } = open(['We open two shops.', 'The end.']);
      const edits = [{ from: 8, to: 11, text: 'three' }];
      await done(access, [{ do: 'words', at: 1, was: 'We open two shops.', edits }], true);
      word.showsOriginal = true;
      expect(textsIn(await anew(word).overview())).toEqual(['We open three shops.', 'The end.']);
    });

    it('gives a style of the document’s own by its name', async () => {
      const { access } = open([{ text: 'A "clause".', style: 'Clause' }, 'Text.']);
      await done(access, [{ do: 'dress', at: 2, was: 'Text.', style: { name: 'Clause' } }]);
      const { paragraphs } = await access.overview();
      expect(paragraphs.map(({ style }) => style)).toEqual(['Clause', 'Clause']);
    });
  });

  describe.each([
    ['tracked', true],
    ['not tracked', false],
  ])(`every step in ${name}, %s`, (_, track) => {
    it.each(ways)('does what it does to a document in memory (%s)', async (__, unknowns) => {
      const doc = documentWith(plan());
      const { word, access } = open(plan(), unknowns);
      for (const make of everything) {
        const step = make((text) => textsIn(doc.info()).indexOf(text) + 1);
        await done(access, [step], track);
        await carry(doc, [step], track);
        const [now, wanted] = [await access.overview(), doc.info()];
        expect(textsIn(now), JSON.stringify(step)).toEqual(textsIn(wanted));
        expect(await anew(word).overview(), JSON.stringify(step)).toEqual(now);
        const plain = (info: DocumentInfo) => told(info).map(({ tracked: ___, ...one }) => one);
        expect(plain(now), JSON.stringify(step)).toEqual(plain(wanted));
      }
      const { paragraphs, comments } = await access.overview();
      expect(paragraphs.find(({ text }) => text.startsWith('Two new'))?.look).toMatchObject({
        ...{ align: 'justify', font: 'Calibri', size: 11 },
      });
      const own = word.chars.filter(({ link, code }) => link && !code);
      expect(own.map(({ c }) => c).join('')).toBe('here');
      expect(comments).toMatchObject([{ on: 'Supplier', text: 'Who?' }]);
      await done(access, [{ do: 'uncomment', id: comments[0].id }]);
      expect((await access.overview()).comments).toEqual([]);
      await done(access, [{ do: 'select', at: 2, to: 3 }]);
      const { selected, tracked } = await access.overview();
      expect(selected).toMatchObject({ from: { at: 2, offset: 0 }, to: { at: 3 } });
      if (!track) expect(tracked).toBe(0);
    });
  });

  describe(`requests one after the other in ${name}`, () => {
    it.each(ways)('come back without being written anew (%s)', async (_, unknowns) => {
      const moves = [{ op: 'move', p: 15, before: 2 }];
      const goes = [{ op: 'delete', section: 'Goals' }];
      for (const requests of [
        [moves, goes],
        // With a deletion of one the other is had back as well, and is no place to write it into.
        [moves, [{ op: 'rewrite', p: 16, text: 'We decide on 3 May, and begin then.' }], goes],
      ]) {
        const { word, access } = open([...plan(), ''], unknowns);
        const before = await access.overview();
        const looks = () =>
          word.chars.map(({ c, look, format }) => JSON.stringify([c, look, format?.style]));
        const first = looks();
        const all = [];
        for (const operations of requests) {
          const read = await readDocument(access);
          const { changes } = resolveChanges(operations, read, { track: true });
          const { rounds, refused } = await applyChanges(access, changes, read, { track: true });
          expect(refused).toEqual([]);
          all.push(rounds);
        }
        for (const rounds of all.reverse())
          expect((await takeBack(access, before.id, rounds)).left).toBe(0);
        expect(textsIn(await access.overview())).toEqual(textsIn(before));
        // Every character looks as it did, also those in the table.
        expect(looks()).toEqual(first);
      }
    });
  });

  describe(`requests by chance in ${name}`, () => {
    it.each(ways)(
      'are carried out and taken back (%s)',
      async (_, unknowns) => {
        for (let seed = 0; seed < 60; seed++) {
          const own = random(seed + 300);
          const track = seed % 3 > 0;
          const given = documentOf(own);
          const doc = documentWith(given);
          const { word, access } = open(given, unknowns);
          const before = await access.overview();
          const read = await readDocument(access);
          const operations = operationsOn(doc, own);
          const said = `seed ${seed + 300}, ${track ? '' : 'not '}tracked: ${JSON.stringify(operations)}`;
          const { changes, after } = resolveChanges(operations, read, { track });
          const { rounds, refused } = await applyChanges(access, changes, read, { track });
          expect(refused, said).toEqual([]);
          const done = await access.overview();
          expect(textsIn(done), said).toEqual(textsIn(after));
          expect(await anew(word).overview(), said).toEqual(done);
          const { left } = await takeBack(access, read.info.id, rounds);
          expect(left, said).toBe(0);
          const now = await access.overview();
          expect(textsIn(now), said).toEqual(textsIn(before));
          if (!track) continue;
          expect(now.tracked, said).toBe(0);
          // What is accepted is what was shown.
          await applyChanges(access, changes, await readDocument(access), { track });
          const { length: count } = done.paragraphs;
          const accept = { do: 'settle', how: 'accept' } as const;
          await access.run(
            [
              { ...accept, at: count + 1, count: 0 },
              { ...accept, at: 1, count },
              { ...accept, at: 1, count: 0 },
            ],
            done.id,
            false,
          );
          const accepted = await access.overview();
          expect(shownIn(accepted), said).toEqual(shownIn(done));
        }
      },
      180_000,
    );
  });
}
