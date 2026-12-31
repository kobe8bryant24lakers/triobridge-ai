// The Mac helper for whole documents, against a Word that is scripted and counts characters. What
// isn't documented about the real Word is tried both ways.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { Given } from '../src/document/memory';
import type { DocumentInfo, Step } from '../src/document/types';
import { REFUSED } from '../src/document/messages';
import { setUiLanguage } from '../src/i18n';
import { carry, documentWith } from './helpers/document';
import { done, textsIn, told, wholeDocuments } from './helpers/whole-documents';
import { macDocument, macHelper, MacWord, type MacUnknowns } from './helpers/word-mac';

beforeEach(() => setUiLanguage('en'));
afterEach(() => setUiLanguage('zh-CN'));

const WAYS: [string, MacUnknowns][] = [
  ['as Word 16.115 does', { deletedInText: false, fineColors: true }],
  ['with what is deleted in its text', { joinsDeleted: false }],
  [
    'one after the other, without what is deleted',
    {
      ...{ atOnce: false, deletedInText: false, copiesDeleted: false },
      ...{ fineColors: true, styleConstants: true, newFirst: false, joinsDeleted: false },
    },
  ],
];
wholeDocuments({
  name: 'Word for Mac',
  ways: WAYS,
  open: (given, unknowns) => {
    const word = new MacWord(given, unknowns);
    return { word, access: macDocument(word) };
  },
  anew: (word) => macDocument(word as MacWord),
  other: { name: 'Notes.docx', full: 'Disk:Notes.docx' },
});

describe('what only Word for Mac does', () => {
  it('neither answers nor closes comments', async () => {
    const access = macDocument(new MacWord(['One.']));
    expect((await access.overview()).plainComments).toBe(true);
    for (const step of [
      { do: 'reply', id: 'c1', text: 'x' },
      { do: 'resolve', id: 'c1', on: true },
    ] as Step[])
      expect(await access.run([step], 'word', false)).toEqual({ replies: [], failed: REFUSED });
  });

  it('finds its places again when the person writes something meanwhile', async () => {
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
    expect(helper({ op: 'documentRun', guard, steps, track: false })).toMatchObject({
      ...{ replies: [{}, {}], failed: null },
    });
    expect(textsIn(await macDocument(word).overview())).toEqual(['Hi! One.', 'Zwei.', 'Drei.']);
  });

  it('is changed in parts when it takes long', () => {
    const texts = Array.from({ length: 30 }, (_, i) => `Text ${i + 1}.`);
    const word = new MacWord(texts, { atOnce: false });
    let now = 0;
    // Two seconds for each time it looks at the clock.
    const helper = macHelper(word, { now: () => (now += 2000) });
    const steps = texts.map((was, i): Step => ({
      ...{ do: 'words', at: i + 1, was, edits: [{ from: 0, to: 4, text: 'Line' }] },
    }));
    const guard = [word.name, word.full];
    const own = helper({ op: 'documentRun', guard, steps, track: false }) as { replies: object[] };
    expect(own.replies.length).toBeGreaterThan(5);
    expect(own.replies.length).toBeLessThan(30);
  });

  /** Forty sections with a heading, two texts and three items: 240 paragraphs. */
  const report = Array.from({ length: 40 }, (_, i): Given[] => [
    `# Section ${i + 1}`,
    `In section ${i + 1} the team recieved 107 orders, and the depot shipped them within 2 days.`,
    { text: `The next review of section ${i + 1} is due in May.`, look: { align: 'justify' } },
    ...['one', 'two', 'three'].map((one) => `- Point ${one} of ${i + 1}`),
  ]).flat();
  const typos = ({ paragraphs }: DocumentInfo) =>
    paragraphs.flatMap(({ text }, i): Step[] => {
      const from = text.indexOf('recieved');
      const edits = [{ from, to: from + 8, text: 'received' }];
      return from < 0 ? [] : [{ do: 'words', at: i + 1, was: text, edits }];
    });

  // A question takes a sixtieth of a second, whatever it is about.
  it('has few questions for a long document, and shares them among helpers', async () => {
    const word = new MacWord(report);
    const doc = documentWith(report);
    const spent: [string, number][] = [];
    const access = macDocument(word, (...own) => spent.push(own));
    const count = (op: string) => spent.filter(([own]) => own === op).map(([, times]) => times);
    const same = async () => {
      const [now, wanted] = [await access.overview(), doc.info()];
      expect(told(now)).toEqual(told(wanted));
      expect(now.paragraphs.map(({ look }) => look.align)).toEqual(
        wanted.paragraphs.map(({ look }) => look.align),
      );
      return now;
    };
    const before = await same();
    expect(count('document')).toHaveLength(1);
    expect(Math.max(...count('document'))).toBeLessThan(60);
    expect(count('documentLooks').length).toBeGreaterThan(5);
    expect(Math.max(...count('documentLooks'))).toBeLessThan(200);

    // Forty words are corrected, each with a deletion and an insertion.
    spent.length = 0;
    await done(access, typos(before), true);
    await carry(doc, typos(before), true);
    expect(count('documentRun')).toHaveLength(1);
    expect(count('documentRun')[0]).toBeLessThan(40 * 8 + 60);

    // What came about there needn't be asked for.
    spent.length = 0;
    expect((await same()).tracked).toBe(80);
    expect(count('documentParts')).toEqual([]);
    expect(count('document')[0]).toBeLessThan(60);

    // For somebody who hasn't been there, several ask for it.
    spent.length = 0;
    const other = macDocument(word, (...own) => spent.push(own));
    expect(told(await other.overview())).toEqual(told(doc.info()));
    expect(count('document')).toHaveLength(2);
    expect(count('documentParts').length).toBeGreaterThan(5);
    expect(Math.max(...spent.map(([, times]) => times))).toBeLessThan(200);

    spent.length = 0;
    const step: Step = { do: 'remove', at: 3, was: [textsIn(doc.info())[2]] };
    await done(access, [step], true);
    await carry(doc, [step], true);
    await same();
    expect(count('documentParts')).toEqual([]);
    expect(count('documentRun')[0]).toBeLessThan(60);

    // All of it is taken back in one go.
    spent.length = 0;
    const back: Step = { do: 'settle', at: 1, count: 239, how: 'reject' };
    await done(access, [back]);
    expect(count('documentRun')[0]).toBeLessThan(60);
    expect(textsIn(await access.overview())).toEqual(textsIn(before));
  }, 60_000);

  it('asks everybody anew when the person has changed something meanwhile', async () => {
    const word = new MacWord(report);
    const access = macDocument(word);
    const before = await access.overview();
    await done(access, typos(before), true);
    await access.overview();
    // A letter before all of them, and as long a text as before.
    word.chars[0].c = '';
    word.chars.splice(3, 1);
    word.chars.unshift({ c: 'X', look: {} });
    const now = await access.overview();
    expect(now.paragraphs[1].text).toContain('received 107');
    expect(now.tracked).toBe(80);
  }, 60_000);

  it('tells the colors of a theme as they are', async () => {
    const access = macDocument(
      new MacWord([{ text: 'Goals', look: { color: '#0F4761' } }, 'Text.'], { fineColors: true }),
    );
    const { paragraphs } = await access.overview();
    expect(paragraphs.map(({ look }) => look.color)).toEqual(['#0F4761', '#000000']);
  });
});
