// The Mac helper for whole documents, against a Word that is scripted and counts characters. What
// isn't documented about the real Word is tried both ways.
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { Given } from '../src/document/memory';
import type { DocumentInfo, Step } from '../src/document/types';
import { REFUSED } from '../src/document/messages';
import { setUiLanguage } from '../src/i18n';
import { textsIn, wholeDocuments } from './helpers/whole-documents';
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
wholeDocuments({
  name: 'Word for Mac',
  ways: WAYS,
  open: (given, unknowns) => {
    const word = new MacWord(given, unknowns);
    return { word, access: macDocument(word) };
  },
  other: { name: 'Notes.docx', full: 'Disk:Notes.docx' },
});

describe('what only Word for Mac does', () => {
  it('neither answers nor closes comments', async () => {
    const access = macDocument(new MacWord(['One.']));
    expect(access.read().plainComments).toBe(true);
    for (const step of [
      { do: 'reply', id: 'c1', text: 'x' },
      { do: 'resolve', id: 'c1', on: true },
    ] as Step[])
      expect(await access.run([step], 'word', false)).toEqual({ replies: [], failed: REFUSED });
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
    // Those that look alike are read in one go.
    const word = new MacWord(
      texts.map((text, i): Given => (i % 2 ? text : { text, look: { align: 'right' } })),
      { atOnce: false },
    );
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
});
