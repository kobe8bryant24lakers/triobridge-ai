import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { ModelError } from '../src/core/model-client';
import { setUiLanguage } from '../src/i18n';
import { does, kindsOf, notesOf, signal, talk, textOf } from './helpers/doc-talk';
import { carry, documentWith, textsOf } from './helpers/document';

beforeEach(() => setUiLanguage('en'));
afterEach(() => setUiLanguage('zh-CN'));

const long = 'The Supplier delivers the goods within 14 days, and the Customer pays on receipt.';
/** Paragraphs that make a document too long to be shown at once. */
const many = (count: number, text: (i: number) => string = (i) => `Paragraph ${i + 1}.`) =>
  Array.from({ length: count }, (_, i) => `${text(i)} ${'word '.repeat(40)}`.trim());

describe('what is selected', () => {
  it('stays what a request is about while it goes on, however long the words get', async () => {
    const { doc, say, asked } = talk(['# Terms', long, 'Leave me.']);
    const from = long.indexOf('the goods');
    doc.selected = { from: { at: 2, offset: from }, to: { at: 2, offset: from + 9 } };
    const turn = await say('More detail', [
      {
        ...does('Done.', { op: 'edit', p: 2, find: 'the goods', with: 'all of the ordered goods' }),
        more: 'where from',
      },
      (message) => {
        expect(message).toContain('in ¶2, the words “all of the ordered goods”');
        return does(
          'Done.',
          { op: 'edit', p: 2, find: 'ordered goods', with: 'ordered goods from Kiel' },
          { op: 'edit', p: 2, find: 'on receipt', with: 'later' },
          { op: 'edit', p: 3, find: 'Leave me', with: 'Take me' },
        );
      },
      does('Done.', { op: 'edit', p: 2, find: 'ordered goods', with: 'ordered goods from Kiel' }),
    ]);
    expect(asked[2]).toContain('Only the selected text may change');
    expect(textsOf(doc)).toEqual([
      'Terms',
      long.replace('the goods', 'all of the ordered goods from Kiel'),
      'Leave me.',
    ]);
    expect(turn.state.phase).toBe('done');
  });

  it('is all that is shown again after a change, when nothing else may be seen', async () => {
    const { doc, say, asked } = talk(['# Secret', long, 'Private.', 'Hidden.']);
    doc.selected = { from: { at: 2, offset: 0 }, to: { at: 3, offset: 8 } };
    await say(
      'Say it twice',
      [
        { ...does('Done.', { op: 'insert', after: 2, text: 'Once more.' }), more: 'the end' },
        does('Done.', { op: 'edit', p: 4, find: 'Private', with: 'Very private' }),
      ],
      { onlySelected: true },
    );
    expect(asked[1]).toContain(`¶2 ${long}\n¶3 Once more.\n¶4 Private.`);
    expect(asked[1]).not.toMatch(/Secret|Hidden/);
    expect(textsOf(doc)[3]).toBe('Very private.');
  });

  it('counts for nothing where the model says that more is meant', async () => {
    const { doc, say } = talk(['# Terms', long, long]);
    doc.selected = { from: { at: 2, offset: 0 }, to: { at: 2, offset: long.length } };
    const changes = [2, 3].map((p) => ({ op: 'edit', p, find: 'goods', with: 'items' }));
    await say('Items, not goods, in both', [
      does('Done.', ...changes),
      { ...does('Done.', ...changes), beyond: true },
    ]);
    expect(textsOf(doc)[2]).toBe(long.replace('goods', 'items'));
  });
});

describe('a conversation', () => {
  it('can agree to what was proposed', async () => {
    const { doc, say, sent } = talk(['# Terms', long], { automatic: false });
    const change = { op: 'edit', p: 2, find: 'on receipt', with: 'on delivery' };
    const first = await say('Is anything unclear?', [does('“On receipt” is.', change)]);
    expect(first.state.asks).toEqual({ kind: 'question' });
    first.discard();
    await say('Yes, do it', [does('It is clear now.', change)], { automatic: true });
    expect(textOf(sent[1][2])).toContain(`[Proposed, not applied: [${JSON.stringify(change)}]]`);
    expect(textsOf(doc)[1]).toContain('on delivery');
  });

  it('takes something back and does another thing instead', async () => {
    const { doc, say, asked } = talk(['# Terms', long]);
    await say('Say later', [
      does('Done.', { op: 'edit', p: 2, find: 'on receipt', with: 'later' }),
    ]);
    const turn = await say('No, take that back and say “on delivery”', [
      does('Done.', { op: 'undo' }, { op: 'edit', p: 2, find: 'later', with: 'on delivery' }),
      does('It says “on delivery”.', { op: 'edit', p: 2, find: 'on receipt', with: 'on delivery' }),
    ]);
    expect(asked[2]).toContain('DONE SO FAR FOR THIS REQUEST\ntook back what the request before');
    expect(textsOf(doc)[1]).toBe(long.replace('on receipt', 'on delivery'));
    expect(kindsOf(turn)).toEqual(['read', 'thought', 'undone', 'thought', 'made']);
  });

  it('leaves alone at Undo what the person went on with', async () => {
    const { doc, say } = talk(['# Terms', long, 'The end.']);
    const turn = await say('Tidy the wording', [
      does(
        'Done.',
        { op: 'edit', p: 2, find: 'on receipt', with: 'later' },
        { op: 'edit', p: 3, find: 'The end', with: 'End' },
      ),
    ]);
    await carry(
      doc,
      [{ do: 'words', at: 3, was: 'End.', edits: [{ from: 3, to: 4, text: '!' }] }],
      false,
    );
    await turn.undo();
    expect(textsOf(doc)).toEqual(['Terms', long, 'End!']);
    expect(turn.state.undone?.left).toBe(1);
  });

  it('goes on from what is done after something went wrong', async () => {
    const { doc, say, asked, turns, answers } = talk(['# Plan']);
    const offline = new ModelError('Offline', 'network');
    const one = { op: 'insert', at: 'end', text: '## One\nText.' };
    await expect(
      say('Write two chapters', [{ ...does('The first.', one), more: 'chapter two' }, offline]),
    ).rejects.toThrow('Offline');
    expect(textsOf(doc)).toEqual(['Plan', 'One', 'Text.']);
    answers(does('Both are there.', one, { op: 'insert', at: 'end', text: '## Two\nMore.' }));
    await turns[0].run(signal());
    expect(asked[2]).toContain('STILL TO DO\nchapter two');
    // Given once more, the first chapter isn't written twice.
    expect(textsOf(doc)).toEqual(['Plan', 'One', 'Text.', 'Two', 'More.']);
    expect(turns[0].past()).not.toHaveProperty('stopped');
  });

  it('asks for less when an answer was cut off', async () => {
    const { say, sent } = talk(['# Plan']);
    const cut = new ModelError('Too long', 'response', undefined, false, '{"think":"x"');
    const turn = await say('Write a chapter', [
      cut,
      does('Done.', { op: 'insert', at: 'end', text: 'Text.' }),
    ]);
    expect(textOf(sent[1][sent[1].length - 1])).toContain('cut off at the length limit');
    expect(turn.state.rounds).toHaveLength(1);
  });

  it('tracks where Word does so by itself, and asks before another language is written', async () => {
    const { doc, say } = talk(documentWith(['# Terms', long], { tracking: true }), {
      track: false,
    });
    const chinese = does('改好了。', {
      ...{ op: 'rewrite', p: 2 },
      text: '供应商在 14 天内交货，客户在收货时付款，这是双方的约定。',
    });
    const turn = await say('改得正式一点', [chinese, chinese]);
    expect(turn.state).toMatchObject({ phase: 'waiting', asks: { kind: 'language' } });
    await turn.apply(turn.chosen, signal());
    expect([doc.info().tracking, doc.info().tracked > 0]).toEqual([true, true]);
  });

  it('goes to a place that an answer or a change names, wherever it is by now', async () => {
    const { doc, say } = talk(['# Terms', long, 'The end.']);
    const turn = await say('Tidy the wording', [
      does('See ¶3.', { op: 'edit', p: 3, find: 'The end', with: 'End' }),
    ]);
    await carry(
      doc,
      [
        {
          ...{ do: 'add', at: 1, side: 'before', was: 'Terms' },
          paragraphs: [{ parts: [{ text: 'Top' }], style: { key: 'normal' } }],
        },
      ],
      false,
    );
    await turn.show({ from: 3, to: 3 });
    expect(doc.selected?.from.at).toBe(4);
    await turn.show({ from: 1, to: 2 });
    expect([doc.selected?.from.at, doc.selected?.to.at]).toEqual([2, 3]);
    await turn.showChange('c1', 0);
    expect(doc.selected?.from.at).toBe(4);
    await carry(doc, [{ do: 'remove', at: 4, was: ['End.'] }], false);
    await expect(turn.showChange('c1', 0)).rejects.toThrow('isn’t there any more');
  });
});

describe('a long document', () => {
  it('goes on right after the part before, whatever was added to it', async () => {
    const { doc, say } = talk(
      many(50, (i) => `Text ${i + 1}.`),
      { room: 6000 },
    );
    const seen: number[] = [];
    const answer = (message: string) => {
      const own = [...message.matchAll(/^¶(\d+) Text (\d+)\./gm)].map(([, p, i]) => [
        Number(p),
        Number(i),
      ]);
      seen.push(...own.map(([, i]) => i));
      const [last] = own[own.length - 1];
      return {
        ...does('Done.', { op: 'insert', after: last, text: 'Between.' }),
        next: true,
      };
    };
    await say('Put a line after each part', [answer, answer]);
    expect(seen).toEqual(Array.from({ length: 50 }, (_, i) => i + 1));
    expect(textsOf(doc).filter((text) => text === 'Between.')).toHaveLength(2);
  });

  it('is put right part by part, before the next one', async () => {
    const { say, asked } = talk(many(40), { room: 6000 });
    const turn = await say('Proofread the whole document', [
      does('Done.', { op: 'edit', p: 1, find: 'Paragraph', with: 'The the paragraph' }),
      does('', { op: 'edit', p: 1, find: 'The the', with: 'The' }),
      does('Done.', { op: 'edit', p: 39, find: 'Paragraph', with: 'Section' }),
    ]);
    expect(asked[1]).toContain('SEEN AFTER YOUR CHANGES\n¶1 has “The the”.');
    expect(asked[1]).toContain('PART 1 of');
    expect(asked[2]).toContain('PART 2 of');
    expect(turn.state.rounds).toHaveLength(3);
  });

  it('proposes what it gathered, though the last part needs nothing', async () => {
    const { doc, say } = talk(many(40), { room: 6000, automatic: false });
    const turn = await say('Proofread the whole document', [
      does('One slip.', { op: 'edit', p: 1, find: 'Paragraph', with: 'Section' }),
      does('Nothing here.'),
    ]);
    expect(turn.state.proposal?.changes).toHaveLength(1);
    await turn.apply(turn.chosen, signal());
    expect(textsOf(doc)[0]).toMatch(/^Section 1/);
    expect(turn.state.phase).toBe('done');
  });

  it('goes on with the next part after a click', async () => {
    const { doc, say, answers, asked } = talk(many(40), { room: 6000 });
    const gone = does('Done.', { op: 'delete', p: 1 });
    const turn = await say('Proofread the whole document', [gone, gone]);
    expect(turn.state).toMatchObject({ phase: 'waiting', asks: { kind: 'gone' } });
    answers(does('Done.', { op: 'edit', p: 39, find: 'Paragraph', with: 'Section' }));
    await turn.apply(turn.chosen, signal());
    expect(asked[2]).toContain('PART 2 of');
    expect(textsOf(doc)).toHaveLength(39);
    expect(turn.state.phase).toBe('done');
  });

  it('is read to its end for a question, with what was found on the way', async () => {
    const { say, asked } = talk(many(40), { room: 6000 });
    const turn = await say('What are the most important points in here?', [
      { ...does('First: 1 and 2.'), next: true },
      does('1, 2 and 39.'),
    ]);
    expect(asked[1]).toContain('WHAT YOU SAID OF THE PARTS BEFORE THIS ONE\nFirst: 1 and 2.');
    expect(turn.state).toMatchObject({ phase: 'done', say: '1, 2 and 39.', earlier: [] });
  });

  it('adds up what couldn’t be done in its parts', async () => {
    const { say } = talk(many(40), { room: 6000 });
    const wrong = { op: 'edit', p: 1, find: 'nowhere', with: 'x' };
    const one = does('Done.', { op: 'edit', p: 1, find: 'Paragraph', with: 'Section' }, wrong);
    const two = does('Done.', { op: 'edit', p: 39, find: 'Paragraph', with: 'Section' }, wrong);
    const turn = await say('Proofread the whole document', [one, one, two, two]);
    expect(notesOf(turn)).toEqual(['2 changes couldn’t be made and were left out.']);
  });

  it('is told in short what was done so far', async () => {
    const { say, asked } = talk(
      many(80, (i) => `Clause ${i + 1} is ok.`),
      { room: 60_000 },
    );
    await say('Improve the wording', [
      {
        ...does(
          'Done.',
          ...Array.from({ length: 80 }, (_, i) => ({
            ...{ op: 'edit', p: i + 1, find: 'is ok', with: 'is fine' },
          })),
        ),
        more: 'the end',
      },
      does('Done.'),
    ]);
    expect(asked[1]).toContain('DONE SO FAR FOR THIS REQUEST\n50 changes before these\n¶51: now');
  });
});
