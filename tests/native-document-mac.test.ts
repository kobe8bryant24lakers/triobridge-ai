// The Mac helper for whole documents, against a Word that is scripted and counts characters: what
// it reads is what a document in memory has, and every step does to it what it does to that one.
// What isn't documented about the real Word is tried both ways.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { applyChanges, takeBack } from '../src/agent/doc/apply';
import { resolveChanges } from '../src/agent/doc/changes';
import { readDocument } from '../src/agent/doc/read';
import type { Given } from '../src/document/memory';
import {
  HAS_OBJECTS,
  LOCKED,
  OTHER_DOCUMENT,
  PARAGRAPH_CHANGED,
  REFUSED,
} from '../src/document/messages';
import type { DocumentAccess, DocumentInfo, Step } from '../src/document/types';
import { setUiLanguage } from '../src/i18n';
import { carry, documentWith } from './helpers/document';
import { documentOf, operationsOn, random } from './helpers/random-document';
import { macDocument, macHelper, MacWord, type MacUnknowns } from './helpers/word-mac';

beforeEach(() => setUiLanguage('en'));
afterEach(() => setUiLanguage('zh-CN'));

const WAYS: [string, MacUnknowns][] = [
  ['all at once, with what is deleted', {}],
  [
    'one after the other, without what is deleted',
    {
      ...{ atOnce: false, deletedInText: false, rowEnds: false, copiesDeleted: false },
      ...{ fineColors: true, styleConstants: true },
    },
  ],
];
const long =
  'The Supplier delivers the goods within 14 days of the order, and the Customer pays them within 30 days of the invoice.';
const plan = (): Given[] => [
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
const told = ({ paragraphs }: DocumentInfo) =>
  paragraphs.map(({ text, key, level, cell, item, tracked }) => ({
    ...{ text, key, level, cell, tracked },
    item: item && { depth: item.depth, ordered: item.ordered },
  }));
const textsIn = ({ paragraphs }: DocumentInfo) => paragraphs.map(({ text }) => text);
async function done(access: DocumentAccess, steps: Step[], track = false) {
  const { replies, failed } = await access.run(steps, 'mac', track);
  expect(failed).toBeUndefined();
  return replies;
}

describe('a document in Word for Mac', () => {
  it.each(WAYS)('is read (%s)', async (_, unknowns) => {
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
    const word = new MacWord(doc, unknowns);
    word.header = 'Confidential';
    const own = macDocument(word).read();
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
      ...{ tracking: false, besides: { headers: true }, plainComments: true },
    });
    expect(own.tracked).toBeGreaterThan(3);
  });

  it.each(WAYS)('tells what is selected (%s)', async (_, unknowns) => {
    const doc = documentWith(['One two.', 'Three.', 'Four five.']);
    await carry(doc, [
      { do: 'words', at: 1, was: 'One two.', edits: [{ from: 0, to: 3, text: 'A' }] },
      { do: 'remove', at: 2, was: ['Three.'] },
    ]);
    const word = new MacWord(doc, unknowns);
    // Deleted words before it count for Word, and not for the reader.
    const from = word.chars.findIndex(({ c }) => c === 't');
    const to = word.chars.map(({ c }) => c).lastIndexOf('f');
    word.selected = { start: from, end: to };
    expect(macDocument(word).read().selected).toEqual({
      from: { at: 1, offset: 2 },
      to: { at: 2, offset: 5 },
    });
    word.story = 'primary header story';
    expect(macDocument(word).read().selected).toBeUndefined();
  });

  it('is the one in front, and can be changed', async () => {
    const word = new MacWord(['One.']);
    const access = macDocument(word);
    const step: Step = { do: 'remove', at: 1, was: ['One.'] };
    word.readOnly = true;
    expect(access.read().locked).toBe(true);
    expect(await access.run([step], 'mac', true)).toEqual({ replies: [], failed: LOCKED });
    word.readOnly = false;
    word.protection = 'allow only reading';
    expect(await access.run([step], 'mac', true)).toEqual({ replies: [], failed: LOCKED });
    word.protection = 'allow only revisions';
    expect(access.read().locked).toBeUndefined();
    word.others = [{ name: 'Notes.docx', full: 'Disk:Notes.docx' }];
    word.front = 1;
    expect(await access.run([], 'mac', true)).toEqual({ replies: [], failed: OTHER_DOCUMENT });
  });

  it.each(WAYS)('keeps footnotes and links whole (%s)', async (_, unknowns) => {
    const parts = [
      ...[{ text: 'We open two' }, { text: '', object: true }, { text: ' shops, see ' }],
      ...[{ text: 'here', link: 'https://x.test/' }, { text: ' and there.' }],
    ];
    const word = new MacWord([{ parts }, 'Other.'], unknowns);
    const access = macDocument(word);
    const was = 'We open two shops, see here and there.';
    expect(textsIn(access.read())).toEqual([was, 'Other.']);
    const words = (edits: { from: number; to: number; text: string }[]): Step => ({
      ...{ do: 'words', at: 1, was, edits },
    });
    expect(
      await access.run(
        [
          { do: 'words', at: 2, was: 'Other.', edits: [{ from: 0, to: 5, text: 'Another' }] },
          words([{ from: 3, to: 17, text: 'x' }]),
        ],
        'mac',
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
    expect(textsIn(access.read())).toEqual([
      ...['We open three new stores, see here or there.', 'Another.'],
    ]);
    expect(word.chars.filter(({ code }) => code === 'begin')).toHaveLength(1);
    expect(word.chars.filter(({ c }) => c === '\u0002')).toHaveLength(1);
  });

  it('stops at what isn’t there any more, and says what is done', async () => {
    const word = new MacWord(['One.', 'Two.', 'Three.']);
    const access = macDocument(word);
    const change = (at: number, was: string): Step => ({
      ...{ do: 'words', at, was, edits: [{ from: 0, to: 1, text: 'X' }] },
    });
    expect(
      await access.run([change(1, 'One.'), change(2, 'Zwei.'), change(3, 'Three.')], 'mac', false),
    ).toEqual({ replies: [{}], failed: PARAGRAPH_CHANGED });
    expect(await access.run([change(9, 'x')], 'mac', false)).toEqual({
      ...{ replies: [], failed: PARAGRAPH_CHANGED },
    });
    // It can't be told to answer a comment.
    expect(await access.run([{ do: 'reply', id: 'c1', text: 'x' }], 'mac', false)).toEqual({
      ...{ replies: [], failed: REFUSED },
    });
    expect(textsIn(access.read())).toEqual(['Xne.', 'Two.', 'Three.']);
    expect(word.tracking).toBe(false);
  });

  it('puts Track Changes back as it was', async () => {
    const word = new MacWord(documentWith(['One.'], { tracking: true }));
    await done(macDocument(word), [
      { do: 'words', at: 1, was: 'One.', edits: [{ from: 0, to: 3, text: 'Two' }] },
    ]);
    expect([word.markup(), word.tracking]).toEqual([['Two.'], true]);
  });

  it('finds its places again when the person writes something meanwhile', () => {
    const word = new MacWord(['One.', 'Two.', 'Three.']);
    let looks = 0;
    // It looks at the clock before every step but the first.
    const helper = macHelper(word, {
      now: () => {
        if (++looks === 2) word.chars.unshift(...[...'Hi! '].map((c) => ({ c, look: {} })));
        return 0;
      },
    });
    const steps: Step[] = [
      { do: 'words', at: 2, was: 'Two.', edits: [{ from: 0, to: 3, text: 'Zwei' }] },
      { do: 'words', at: 3, was: 'Three.', edits: [{ from: 0, to: 5, text: 'Drei' }] },
    ];
    const guard = [word.name, word.full];
    expect(helper({ op: 'documentRun', guard, steps, track: false })).toEqual({
      ...{ replies: [{}, {}], failed: null },
    });
    expect(textsIn(macDocument(word).read())).toEqual(['Hi! One.', 'Zwei.', 'Drei.']);
  });

  it('is read and changed in parts when it takes long', async () => {
    const texts = Array.from({ length: 30 }, (_, i) => `Text ${i + 1}.`);
    const word = new MacWord(texts, { atOnce: false });
    let now = 0;
    // Two seconds for each time it looks at the clock.
    const helper = macHelper(word, { now: () => (now += 2000) });
    const first = helper({ op: 'document' }) as { info: DocumentInfo; next: number };
    expect(first.next).toBeGreaterThan(5);
    expect(first.next).toBeLessThan(30);
    const more = helper({ op: 'document', from: first.next }) as { info: DocumentInfo };
    expect(more.info.paragraphs[0].text).toBe(`Text ${first.next + 1}.`);
    expect(more.info).not.toHaveProperty('tables');
    const steps = texts.map((was, i): Step => ({
      ...{ do: 'words', at: i + 1, was, edits: [{ from: 0, to: 4, text: 'Line' }] },
    }));
    const guard = [word.name, word.full];
    const own = helper({ op: 'documentRun', guard, steps, track: false }) as { replies: object[] };
    expect(own.replies.length).toBeGreaterThan(5);
    expect(own.replies.length).toBeLessThan(30);
  });

  it('gives a style of the document’s own by its name', async () => {
    const word = new MacWord([{ text: 'A "clause".', style: 'Clause' }, 'Text.']);
    await done(macDocument(word), [
      { do: 'dress', at: 2, was: 'Text.', style: { name: 'Clause' } },
    ]);
    expect(
      macDocument(word)
        .read()
        .paragraphs.map(({ style }) => style),
    ).toEqual([...['Clause', 'Clause']]);
  });
});

/** Steps that do every kind of thing there is, one after the other, by where a text is by then. */
const everything: ((at: (text: string) => number) => Step)[] = [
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
describe.each([
  ['tracked', true],
  ['not tracked', false],
])('every step in Word for Mac, %s', (_, track) => {
  it.each(WAYS)('does what it does to a document in memory (%s)', async (__, unknowns) => {
    const doc = documentWith(plan());
    const word = new MacWord(plan(), unknowns);
    const access = macDocument(word);
    for (const make of everything) {
      const step = make((text) => textsIn(doc.info()).indexOf(text) + 1);
      await done(access, [step], track);
      await carry(doc, [step], track);
      const [now, wanted] = [access.read(), doc.info()];
      expect(textsIn(now), JSON.stringify(step)).toEqual(textsIn(wanted));
      const plain = (info: DocumentInfo) => told(info).map(({ tracked: ___, ...one }) => one);
      expect(plain(now), JSON.stringify(step)).toEqual(plain(wanted));
    }
    const { paragraphs, comments } = access.read();
    expect(paragraphs.find(({ text }) => text.startsWith('Two new'))?.look).toMatchObject({
      ...{ align: 'justify', font: 'Calibri', size: 11 },
    });
    const own = word.chars.filter(({ link, code }) => link && !code);
    expect(own.map(({ c }) => c).join('')).toBe('here');
    expect(comments).toMatchObject([{ on: 'Supplier', text: 'Who?' }]);
    await done(access, [{ do: 'uncomment', id: comments[0].id }]);
    expect(access.read().comments).toEqual([]);
    await done(access, [{ do: 'select', at: 2, to: 3 }]);
    expect(access.read().selected).toMatchObject({ from: { at: 2, offset: 0 }, to: { at: 3 } });
    if (!track) expect(access.read().tracked).toBe(0);
  });
});

describe('requests by chance in Word for Mac', () => {
  for (const [name, unknowns] of WAYS)
    it(`are carried out and taken back (${name})`, async () => {
      for (let seed = 0; seed < 60; seed++) {
        const own = random(seed + 300);
        const track = seed % 3 > 0;
        const given = documentOf(own);
        const doc = documentWith(given);
        const word = new MacWord(given, unknowns);
        const access = macDocument(word);
        const before = access.read();
        const read = await readDocument(access);
        const operations = operationsOn(doc, own);
        const said = `seed ${seed + 300}, ${track ? '' : 'not '}tracked: ${JSON.stringify(operations)}`;
        const { changes, after } = resolveChanges(operations, read, { track });
        const { rounds, refused } = await applyChanges(access, changes, read, { track });
        expect(refused, said).toEqual([]);
        expect(textsIn(access.read()), said).toEqual(textsIn(after));
        const { left } = await takeBack(access, 'mac', rounds);
        expect(left, said).toBe(0);
        expect(textsIn(access.read()), said).toEqual(textsIn(before));
        if (track) expect(access.read().tracked, said).toBe(0);
      }
    });
});
