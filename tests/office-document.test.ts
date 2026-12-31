// The pane's connection to Word, against a Word behind Office.js that has a document in memory:
// what it reads is what is there, and every step does to it what it does to that document itself.
// What isn't documented about the real Word is tried both ways.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { applyChanges, takeBack } from '../src/agent/doc/apply';
import { resolveChanges } from '../src/agent/doc/changes';
import { readDocument } from '../src/agent/doc/read';
import type { Given, MemoryDocument } from '../src/document/memory';
import {
  HAS_OBJECTS,
  LOCKED,
  OTHER_DOCUMENT,
  PARAGRAPH_CHANGED,
  REFUSED,
} from '../src/document/messages';
import type { DocumentAccess, DocumentInfo, Step } from '../src/document/types';
import { setUiLanguage } from '../src/i18n';
import { createDocumentAccess } from '../src/office/document';
import { carry, documentWith } from './helpers/document';
import { documentOf, operationsOn, random } from './helpers/random-document';
import { wordWith, type Unknowns } from './helpers/word-js';

beforeEach(() => setUiLanguage('en'));
afterEach(() => {
  setUiLanguage('zh-CN');
  vi.unstubAllGlobals();
});

const BOTH: [string, Unknowns][] = [
  ['texts have all there is in them', {}],
  [
    'texts have only what is read',
    {
      ...{ deletedInText: false, objectsInText: false },
      ...{ searchesDeleted: false, extraParagraph: false },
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
/** What there is, but for what only this read calls so. */
const stateOf = (doc: MemoryDocument) => {
  const { id: _, name: __, selected: ___, comments, ...info } = doc.info();
  return {
    ...info,
    comments: comments.map(({ id: ____, ...one }) => one),
    marks: info.paragraphs.map((_____, i) => doc.markup(i + 1)),
  };
};
const accessOf = () => createDocumentAccess()!;
async function done(access: DocumentAccess, steps: Step[], track = false) {
  const { replies, failed } = await access.run(steps, 'pane', track);
  expect(failed).toBeUndefined();
  return replies;
}

describe('the document of the pane', () => {
  it('needs a Word that is new enough', () => {
    wordWith(documentWith(['A']), { version: '1.5' });
    expect(createDocumentAccess()).toBeUndefined();
    wordWith(documentWith(['A']));
    expect(createDocumentAccess()).toBeDefined();
  });

  it.each(BOTH)('tells what is in it (%s)', async (_, unknowns) => {
    const doc = documentWith(plan(), {
      author: 'Ben',
      besides: { headers: true, notes: 2, pictures: 1 },
    });
    await carry(doc, [
      {
        do: 'comment',
        at: 3,
        was: 'We open two shops soon.',
        part: { from: 8, to: 17 },
        text: 'Two?',
      },
      { do: 'words', at: 8, was: long, edits: [{ from: 40, to: 42, text: '21' }] },
      { do: 'remove', at: 7, was: ['Second'] },
      { do: 'removeRows', table: 1, at: 2, count: 1 },
    ]);
    await carry(doc, [{ do: 'reply', id: doc.info().comments[0].id, text: 'North and South.' }]);
    doc.selected = { from: { at: 3, offset: 8 }, to: { at: 7, offset: 45 } };
    wordWith(doc, unknowns);
    const own = await accessOf().overview();
    const { id: _id, name: _name, ...wanted } = doc.info();
    expect(own).toMatchObject({ id: 'pane', name: 'Lease draft.docx' });
    expect(own.paragraphs).toEqual(wanted.paragraphs);
    expect(own).toEqual({ ...wanted, id: 'pane', name: 'Lease draft.docx' });
  });

  it('takes the letter o for the bullet that it is below another one', async () => {
    const doc = documentWith(['- North', '- South', '- East', '- West', '1. First', '1. Second']);
    const wants = (at: number, was: string, depth: number, ordered = false): Step => ({
      ...{ do: 'dress', at, was, item: { depth, ordered } },
    });
    await carry(doc, [wants(2, 'South', 1), wants(3, 'East', 2), wants(6, 'Second', 1, true)]);
    wordWith(doc);
    const access = accessOf();
    const items = async () => (await access.overview()).paragraphs.map(({ item }) => item);
    const now = await items();
    expect(now.map((item) => [item!.depth, item!.ordered])).toEqual([
      ...[
        [0, false],
        [1, false],
        [2, false],
        [0, false],
      ],
      ...[
        [0, true],
        [1, true],
      ],
    ]);
    // A number instead of it is something else, and so is one below it.
    await done(access, [
      wants(2, 'South', 1, true),
      wants(3, 'East', 1),
      wants(4, 'West', 1, true),
    ]);
    expect((await items()).slice(0, 4).map((item) => [item!.depth, item!.ordered])).toEqual([
      ...[
        [0, false],
        [1, true],
      ],
      ...[
        [1, false],
        [1, true],
      ],
    ]);
  });

  it('tells where nothing is selected in the text, and what can’t be changed', async () => {
    const doc = documentWith(['A']);
    doc.selected = undefined;
    wordWith(doc, { url: '', readOnly: true });
    expect(await accessOf().overview()).toMatchObject({ name: 'Document', locked: true });
    expect((await accessOf().overview()).selected).toBeUndefined();
    expect(await accessOf().run([{ do: 'remove', at: 1, was: ['A'] }], 'pane', true)).toEqual({
      replies: [],
      failed: LOCKED,
    });
    wordWith(doc);
    expect(await accessOf().run([], 'another', true)).toEqual({
      replies: [],
      failed: OTHER_DOCUMENT,
    });
  });

  it.each(BOTH)('finds the right words among others like them (%s)', async (_, unknowns) => {
    const text = 'the cat, the “the” cat, the the cat ^ the 5^3 cat';
    const doc = documentWith([text, 'aaaa aaa']);
    // A deleted “the ” before the others would shift them.
    await carry(doc, [{ do: 'words', at: 1, was: text, edits: [{ from: 0, to: 4, text: '' }] }]);
    const now = text.slice(4);
    const word = wordWith(doc, unknowns);
    const access = accessOf();
    const places = [...now.matchAll(/the/g)].map(({ index }) => index);
    const edits = [places[1], places[3]].map((from) => ({ from, to: from + 3, text: 'THE' }));
    const at = now.indexOf('^3');
    await done(
      access,
      [
        { do: 'words', at: 1, was: now, edits: [...edits, { from: at, to: at + 2, text: '³' }] },
        // Two of four letters, which Word finds only from the left.
        { do: 'words', at: 2, was: 'aaaa aaa', edits: [{ from: 1, to: 3, text: 'b' }] },
      ],
      true,
    );
    expect(doc.info().paragraphs.map((one) => one.text)).toEqual([
      'cat, the “THE” cat, the THE cat ^ the 5³ cat',
      'aba aaa',
    ]);
    // Paragraphs side by side go over together.
    expect(word.syncs).toBeLessThan(20);
    expect(word.mode).toBe('Off');
  });

  it.each(BOTH)('writes nothing over a footnote (%s)', async (_, unknowns) => {
    const parts = [{ text: 'We open two' }, { text: '', object: true }, { text: ' shops soon.' }];
    const doc = documentWith([{ parts }, 'Other.']);
    wordWith(doc, unknowns);
    const access = accessOf();
    const was = 'We open two shops soon.';
    const step = (edits: { from: number; to: number; text: string }[]): Step => ({
      ...{ do: 'words', at: 1, was, edits },
    });
    expect(
      await access.run(
        [
          { do: 'words', at: 2, was: 'Other.', edits: [{ from: 0, to: 5, text: 'Another' }] },
          step([{ from: 3, to: 17, text: 'x' }]),
        ],
        'pane',
        true,
      ),
    ).toEqual({ replies: [{}], failed: HAS_OBJECTS });
    // Words on either side of it are fine, and so is a place right behind it.
    await done(access, [
      step([
        { from: 8, to: 11, text: 'three' },
        { from: 11, to: 11, text: ' new' },
        { from: 12, to: 17, text: 'stores' },
      ]),
    ]);
    expect(doc.info().paragraphs.map(({ text }) => text)).toEqual([
      'We open three new stores soon.',
      'Another.',
    ]);
  });

  it('stops at what isn’t there any more, and says what is done', async () => {
    const doc = documentWith(['One.', 'Two.', 'Three.']);
    const word = wordWith(doc);
    const change = (at: number, was: string): Step => ({
      ...{ do: 'words', at, was, edits: [{ from: 0, to: 1, text: 'X' }] },
    });
    const access = accessOf();
    expect(
      await access.run([change(1, 'One.'), change(2, 'Zwei.'), change(3, 'Three.')], 'pane', false),
    ).toEqual({ replies: [{}], failed: PARAGRAPH_CHANGED });
    expect(await access.run([change(9, 'x')], 'pane', false)).toEqual({
      ...{ replies: [], failed: PARAGRAPH_CHANGED },
    });
    // Word itself may refuse something: what came before is told as done.
    word.breaks = 'startNewList';
    expect(
      await access.run(
        [
          change(2, 'Two.'),
          { do: 'dress', at: 3, was: 'Three.', item: { depth: 0, ordered: false } },
        ],
        'pane',
        true,
      ),
    ).toEqual({ replies: [{}], failed: REFUSED });
    expect(doc.info().paragraphs.map(({ text }) => text)).toEqual(['Xne.', 'Xwo.', 'Three.']);
    expect(word.mode).toBe('Off');
  });

  it('puts Track Changes back as it was', async () => {
    const doc = documentWith(['One.'], { tracking: true });
    const word = wordWith(doc);
    await done(accessOf(), [
      { do: 'words', at: 1, was: 'One.', edits: [{ from: 0, to: 3, text: 'Two' }] },
    ]);
    expect([doc.markup(1), word.mode]).toEqual(['Two.', 'TrackAll']);
  });
});

/** Steps that do every kind of thing there is, one after the other. */
const everything: Step[] = [
  {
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
  },
  {
    do: 'words',
    at: 8,
    was: 'We open two shops soon.',
    edits: [{ from: 8, to: 11, text: 'three' }],
  },
  { do: 'dress', at: 8, was: 'We open three shops soon.', style: { key: 'heading 2' } },
  {
    do: 'dress',
    at: 8,
    was: 'We open three shops soon.',
    part: { from: 3, to: 7 },
    look: { italic: true, highlight: 'yellow' },
  },
  { do: 'dress', at: 9, was: 'North by May', item: { depth: 0, ordered: true, first: true } },
  { do: 'dress', at: 10, was: 'South by June', item: null },
  { do: 'dress', at: 13, was: long, look: { size: 12, color: '#C00000', before: 6, line: 1.5 } },
  { do: 'move', at: 11, was: ['First', 'Second'], to: 7, side: 'before', beside: 'Goals' },
  {
    // Not beside the other one: two that touch are one.
    ...{ do: 'addTable', at: 9, side: 'after', was: 'Goals' },
    rows: [
      ['a', 'b'],
      ['1', '2'],
    ],
  },
  { do: 'addRows', table: 2, at: 3, side: 'after', rows: [['Power', 'Eve']] },
  { do: 'removeRows', table: 2, at: 2, count: 1 },
  { do: 'addColumn', table: 1, at: 1, side: 'before', cells: ['z', '0'] },
  { do: 'removeColumn', table: 1, at: 3 },
  { do: 'comment', at: 17, was: long, part: { from: 4, to: 12 }, text: 'Who?' },
  { do: 'remove', at: 9, was: ['Goals'] },
];
describe.each([
  ['tracked', true],
  ['not tracked', false],
])('every step in Word, %s', (_, track) => {
  it.each(BOTH)('does what it does to the document itself (%s)', async (__, unknowns) => {
    const [plain, own] = [documentWith(plan()), documentWith(plan())];
    wordWith(own, unknowns);
    const access = accessOf();
    for (const step of everything) {
      await done(access, [step], track);
      await carry(plain, [step], track);
      const [now, wanted] = [stateOf(own), stateOf(plain)];
      expect(
        now.paragraphs.map((one) => one.text),
        JSON.stringify(step),
      ).toEqual(wanted.paragraphs.map((one) => one.text));
      const told = (all: DocumentInfo['paragraphs']) =>
        all.map(({ item, style, level, cell }) => ({
          ...{ style, level, cell },
          item: item && { depth: item.depth, ordered: item.ordered },
        }));
      expect(told(now.paragraphs), JSON.stringify(step)).toEqual(told(wanted.paragraphs));
    }
    // What it reads afterwards is what is there. The signs of bullets are Word's own.
    const { id: _id, name: _name, ...info } = own.info();
    const read = await access.overview();
    for (const { item } of [...read.paragraphs, ...info.paragraphs])
      if (item && !item.ordered) item.sign = '•';
    expect(read).toEqual({ ...info, id: 'pane', name: 'Lease draft.docx' });
    const { paragraphs, comments } = own.info();
    expect(paragraphs[2].look).toMatchObject({ align: 'justify' });
    expect(own.partsAt(3).map(({ text, look, link }) => [text, look?.bold, link])).toEqual([
      ...[
        ['Two ', false, undefined],
        ['new', true, undefined],
        [' shops, see ', false, undefined],
      ],
      ...[
        ['here', false, 'https://x.test/'],
        ['.', false, undefined],
      ],
    ]);
    expect(comments).toMatchObject([{ on: 'Supplier', text: 'Who?' }]);
    // Comments are answered, closed and taken out by the names they have.
    const id = comments[0].id;
    await done(access, [
      { do: 'reply', id, text: 'Us.' },
      { do: 'resolve', id, on: true },
    ]);
    expect(own.info().comments).toMatchObject([{ resolved: true, replies: [{ text: 'Us.' }] }]);
    await done(access, [{ do: 'uncomment', id }]);
    expect(own.info().comments).toEqual([]);
    await done(access, [{ do: 'select', at: 2, to: 3 }]);
    expect(own.selected).toMatchObject({ from: { at: 2, offset: 0 }, to: { at: 3 } });
  });
});

describe('requests by chance in Word', () => {
  for (const [name, unknowns] of BOTH)
    it(`are carried out and taken back (${name})`, async () => {
      for (let seed = 0; seed < 60; seed++) {
        const own = random(seed + 300);
        const track = seed % 3 > 0;
        const given = documentOf(own);
        const doc = documentWith(given);
        wordWith(doc, unknowns);
        const access = accessOf();
        const before = stateOf(doc);
        const read = await readDocument(access);
        const operations = operationsOn(doc, own);
        const said = `seed ${seed + 300}, ${track ? '' : 'not '}tracked: ${JSON.stringify(operations)}`;
        const { changes, after } = resolveChanges(operations, read, { track });
        const { rounds, refused } = await applyChanges(access, changes, read, { track });
        expect(refused, said).toEqual([]);
        expect(
          doc.info().paragraphs.map(({ text }) => text),
          said,
        ).toEqual(after.paragraphs.map(({ text }) => text));
        const { left } = await takeBack(access, 'pane', rounds);
        expect(left, said).toBe(0);
        expect(
          doc.info().paragraphs.map(({ text }) => text),
          said,
        ).toEqual(before.paragraphs.map(({ text }) => text));
        if (track) expect(doc.info().tracked, said).toBe(0);
      }
    });
});
