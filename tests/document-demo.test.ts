import { afterEach, describe, expect, it } from 'vitest';
import { demoDocAnswer } from '../src/agent/doc/demo';
import { readDocument } from '../src/agent/doc/read';
import { DocTurn } from '../src/agent/doc/turn';
import { setUiLanguage, type UiLanguage } from '../src/i18n';
import { createDemoDocument } from '../src/office/document-demo';
import { textOf } from './helpers/doc-talk';
import { documentWith, carry, textsOf } from './helpers/document';

afterEach(() => setUiLanguage('zh-CN'));

const languages: UiLanguage[] = ['zh-CN', 'en'];
describe('the document of the browser demo', () => {
  it('has something of everything, and something to put right', async () => {
    for (const language of languages) {
      setUiLanguage(language);
      const doc = createDemoDocument('basic');
      const { info, noticed } = await readDocument(doc);
      expect(info.paragraphs[0].key).toBe('title');
      expect(info.tables).toHaveLength(1);
      expect(info.paragraphs.some(({ item }) => item)).toBe(true);
      expect(noticed.map(({ kind }) => kind)).toEqual(
        expect.arrayContaining(['repeated', 'headings']),
      );
      const complex = createDemoDocument('complex').info();
      expect(complex.paragraphs.filter(({ level }) => level).length).toBeGreaterThan(3);
      expect(complex.tables.length).toBeGreaterThan(0);
    }
  });

  it('is really changed by the fixed answers, and taken back', async () => {
    const say = async (words: string, scenario: 'basic' | 'complex') => {
      const doc = createDemoDocument(scenario);
      const before = textsOf(doc);
      const turn = new DocTurn({
        ...{ words, automatic: true, track: true, access: doc, turns: [] },
        context: { materials: [], includeImages: false },
        request: (messages) =>
          Promise.resolve(demoDocAnswer(words, textOf(messages[messages.length - 1]))),
        onChange: () => undefined,
      });
      await turn.run(new AbortController().signal);
      const after = textsOf(doc);
      if (turn.canUndo) await turn.undo();
      expect(textsOf(doc)).toEqual(before);
      return { turn, before, after };
    };
    for (const language of languages) {
      setUiLanguage(language);
      const zh = language === 'zh-CN';
      for (const scenario of ['basic', 'complex'] as const) {
        const asked = await say(zh ? '还有什么没完成？' : 'What is still open?', scenario);
        expect(asked.turn.state.say).toMatch(/¶\d+/);
        expect(asked.after).toEqual(asked.before);
        for (const words of zh
          ? ['检查错别字和术语', '在开头加一段摘要']
          : [
              'Proofread this document. Leave all that is right as it is.',
              'Write an executive summary at the top',
            ]) {
          const { turn, before, after } = await say(words, scenario);
          expect([words, scenario, turn.state.phase]).toEqual([words, scenario, 'done']);
          expect(turn.state.omitted.map((note) => note())).toEqual([]);
          expect(after).not.toEqual(before);
          expect(turn.state.steps.map(({ kind }) => kind)).not.toContain('returned');
        }
      }
    }
  });
});

describe('a view of a document in memory', () => {
  it('shows what goes and what comes', async () => {
    const doc = documentWith(['# Terms', 'We open two shops.', '- North', [['A', 'B']]]);
    await carry(doc, [
      {
        ...{ do: 'words', at: 2, was: 'We open two shops.' },
        edits: [{ from: 8, to: 11, text: 'three' }],
      },
      { do: 'remove', at: 3, was: ['North'] },
    ]);
    expect(doc.view()).toMatchObject([
      { level: 1, runs: [{ text: 'Terms' }] },
      {
        runs: [
          { text: 'We open ' },
          { text: 'two', mark: 'deleted' },
          { text: 'three', mark: 'added' },
          { text: ' shops.' },
        ],
      },
      { sign: '•', mark: 'deleted', runs: [{ text: 'North' }] },
      { rows: [{ cells: [[{ runs: [{ text: 'A' }] }], [{ runs: [{ text: 'B' }] }]] }] },
      // Word has a paragraph after a table that comes last.
      { runs: [] },
    ]);
  });
});
