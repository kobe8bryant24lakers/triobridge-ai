import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import { withPlaces } from '../src/agent/doc/said';
import { whatStays } from '../src/agent/doc/wording';
import { does, kindsOf as kinds, notesOf as notes, signal, talk, textOf } from './helpers/doc-talk';
import { carry, documentWith, FILLER, textsOf } from './helpers/document';

const long = 'The Supplier delivers the goods within 14 days, and the Customer pays on receipt.';

beforeEach(() => setUiLanguage('en'));
afterEach(() => setUiLanguage('zh-CN'));

describe('a request about a document', () => {
  it('is answered without a change', async () => {
    const { doc, say, asked } = talk(['# Terms', long]);
    const turn = await say('When are the goods delivered?', [
      { think: 'You want one fact.', say: 'Within 14 days (¶2).', changes: [] },
    ]);
    expect(turn.state).toMatchObject({ phase: 'done', say: 'Within 14 days (¶2).', rounds: [] });
    expect(textsOf(doc)).toEqual(['Terms', long]);
    expect(asked[0]).toContain('REQUEST\nWhen are the goods delivered?\n(This is a question.');
    expect(asked[0]).toContain('DOCUMENT “Document.docx”\n¶1 # Terms\n¶2 The Supplier');
    expect(kinds(turn)).toEqual(['read', 'thought']);
  });

  it('is carried out at once in Auto-edit, as tracked changes, and taken back by Undo', async () => {
    const { doc, say } = talk(['# Terms', long]);
    const turn = await say('Make it 21 days', [
      {
        think: 'x',
        say: 'It is 21 days now.',
        changes: [{ op: 'edit', p: 2, find: '14 days', with: '21 days' }],
      },
    ]);
    expect(textsOf(doc)[1]).toBe(long.replace('14', '21'));
    expect(doc.markup(2)).toContain('[-14-][+21+]');
    expect(doc.info().tracking).toBe(false);
    expect(kinds(turn)).toEqual(['read', 'thought', 'made']);
    expect(turn.canUndo).toBe(true);
    await turn.undo();
    expect([textsOf(doc)[1], doc.info().tracked]).toEqual([long, 0]);
    expect(turn.state.undone).toEqual({ left: 0, stays: [] });
  });

  it('is written plainly when changes aren’t to be tracked, and can be accepted when they are', async () => {
    const edit = {
      think: 'x',
      say: 'Done.',
      changes: [{ op: 'edit', p: 2, find: '14', with: '21' }],
    };
    const plain = talk(['# Terms', long]);
    await plain.say('Make it 21 days', [edit], { track: false });
    expect(plain.doc.info().tracked).toBe(0);
    const { doc, say } = talk(['# Terms', long]);
    const turn = await say('Make it 21 days', [edit]);
    expect(turn.canAccept).toBe(true);
    await turn.accept();
    expect([doc.info().tracked, turn.canAccept, turn.canUndo]).toEqual([0, false, true]);
    expect(textsOf(doc)[1]).toContain('21 days');
    await turn.undo();
    expect(textsOf(doc)[1]).toBe(long);
  });

  it('waits for a click in Ask first, and does what is ticked', async () => {
    const { doc, say } = talk(['# Terms', long, 'The end.']);
    const turn = await say(
      'Tidy the wording',
      [
        {
          think: 'x',
          say: 'Two small changes.',
          changes: [
            { op: 'edit', p: 2, find: 'on receipt', with: 'when they arrive' },
            { op: 'edit', p: 3, find: 'The end', with: 'End' },
          ],
        },
      ],
      { automatic: false },
    );
    expect(turn.state.phase).toBe('waiting');
    expect(turn.state.proposal?.changes.map(({ id }) => id)).toEqual(['c1', 'c2']);
    expect(textsOf(doc)[2]).toBe('The end.');
    turn.leave(['c1']);
    await turn.apply(turn.chosen, signal());
    expect(textsOf(doc).slice(1)).toEqual([long, 'End.']);
    expect(turn.past().done).toEqual([
      '¶3: now “End.” (was “The end.”)',
      expect.stringContaining('left out by the person: ¶2'),
    ]);
  });

  it('goes back to the model when it can’t be done, and does the better one of two', async () => {
    const { doc, say, asked } = talk(['# Terms', long]);
    const turn = await say('Say 21 days', [
      {
        think: 'x',
        say: 'Done.',
        changes: [{ op: 'edit', p: 2, find: '15 days', with: '21 days' }],
      },
      {
        think: 'x',
        say: 'It is 21 days now.',
        changes: [{ op: 'edit', p: 2, find: '14 days', with: '21 days' }],
      },
    ]);
    expect(asked[1]).toContain('1 edit: ¶2 doesn’t have “15 days”. It reads: “The Supplier');
    expect(textsOf(doc)[1]).toContain('21 days');
    expect(turn.state.say).toBe('It is 21 days now.');
    expect(kinds(turn)).toEqual(['read', 'thought', 'returned', 'thought', 'made']);
    // What stays impossible is told, and the rest is done.
    const other = talk(['# Terms', long, 'The end.']);
    const wrong = { op: 'edit', p: 2, find: 'nowhere', with: 'x' };
    const right = { op: 'edit', p: 3, find: 'The end', with: 'End' };
    const again = { think: 'x', say: 'Done.', changes: [wrong, right] };
    const partly = await other.say('Tidy it up', [again, again]);
    expect(textsOf(other.doc)[2]).toBe('End.');
    expect(notes(partly)).toEqual(['1 change couldn’t be made and was left out.']);
  });

  it('asks before something goes that nobody wanted to go', async () => {
    const { doc, say } = talk(['# Terms', long, long, 'The end.']);
    const answer = { think: 'x', say: 'Shorter now.', changes: [{ op: 'delete', p: 3 }] };
    const turn = await say('Make it nicer', [answer, answer]);
    expect(turn.state).toMatchObject({ phase: 'waiting', asks: { kind: 'gone' } });
    expect(textsOf(doc)).toHaveLength(4);
    await turn.apply(['c1'], signal());
    expect(textsOf(doc)).toHaveLength(3);
  });

  it('asks before figures are written that are from nowhere', async () => {
    const { say, asked } = talk(['# Terms', long]);
    const answer = {
      ...{ think: 'x', say: 'Added.' },
      changes: [{ op: 'insert', after: 2, text: 'Last year 93% came in time.' }],
    };
    const turn = await say('Add a sentence on how reliable we are', [answer, answer]);
    expect(asked[1]).toContain('nowhere in the document, the files or the conversation: 93%');
    expect(turn.state).toMatchObject({
      phase: 'waiting',
      asks: { kind: 'unknown', figures: ['93%'] },
    });
  });

  it('doesn’t change what a question is about, and proposes what the model would', async () => {
    const { doc, say } = talk(['# Terms', 'We recieve the goods.']);
    const turn = await say('Are there any typos?', [
      {
        think: 'x',
        say: 'Yes: “recieve” in ¶2.',
        changes: [{ op: 'edit', p: 2, find: 'recieve', with: 'receive' }],
      },
    ]);
    expect(turn.state).toMatchObject({
      phase: 'waiting',
      asks: { kind: 'question' },
      say: 'Yes: “recieve” in ¶2.',
    });
    expect(textsOf(doc)[1]).toBe('We recieve the goods.');
  });

  it('is about the selected words only, unless it says otherwise', async () => {
    const { doc, say, asked } = talk(['# Terms', long, long]);
    doc.selected = { from: { at: 2, offset: 0 }, to: { at: 2, offset: long.length } };
    const answer = {
      ...{ think: 'x', say: 'Done.' },
      changes: [2, 3].map((p) => ({ op: 'edit', p, find: 'goods', with: 'items' })),
    };
    const turn = await say('Say items instead of goods', [answer, answer]);
    expect(asked[0]).toContain('SELECTED\n¶2. Only this may be changed');
    expect(textsOf(doc).slice(1)).toEqual([long.replace('goods', 'items'), long]);
    expect(notes(turn)).toEqual([
      'Only the selected text. 1 change to anything else was left out.',
    ]);
    await say('Say items instead of goods in the whole document', [
      { think: 'x', say: 'Done.', changes: [{ op: 'replace', find: 'goods', with: 'items' }] },
    ]);
    expect(textsOf(doc)[2]).toBe(long.replace('goods', 'items'));
  });

  it('can be about nothing else than the selected words, which is all the model sees', async () => {
    const { doc, say, asked } = talk(['# Secret', long, 'Private.']);
    doc.selected = { from: { at: 2, offset: 4 }, to: { at: 2, offset: 12 } };
    await say(
      'Another word for it',
      [
        {
          think: 'x',
          say: 'Done.',
          changes: [{ op: 'edit', p: 2, find: 'Supplier', with: 'Seller' }],
        },
      ],
      { onlySelected: true },
    );
    expect(asked[0]).toContain('\n¶2 Supplier');
    expect(asked[0]).not.toMatch(/Secret|Private|Customer/);
    expect(textsOf(doc)[1]).toContain('The Seller delivers');
    doc.selected = { from: { at: 3, offset: 0 }, to: { at: 3, offset: 0 } };
    await expect(say('Another word', [], { onlySelected: true })).rejects.toThrow(
      'Nothing is selected.',
    );
  });

  it('knows what was said and done before, and takes it back on a word', async () => {
    const { doc, say, asked, turns } = talk(['# Terms', long]);
    await say('Say 21 days', [
      {
        think: 'x',
        say: 'It is 21 days now.',
        changes: [{ op: 'edit', p: 2, find: '14 days', with: '21 days' }],
      },
    ]);
    await say('And who pays?', [{ think: 'x', say: 'The Customer (¶2).', changes: [] }]);
    expect(asked[1]).toContain('LAST CHANGED\n¶2 “The Supplier delivers the goods within 21 days');
    await say('undo that');
    expect(textsOf(doc)[1]).toBe(long);
    expect(asked).toHaveLength(2);
    expect(turns[0].state.undone).toBeDefined();
  });

  it('says so when what is to be undone is from an earlier session', async () => {
    const { doc, say, asked } = talk(['# Terms', long]);
    const before = { words: 'Say 14 days', say: 'Done.', done: ['¶2: “21” → “14”'], before: true };
    const more = { turns: [before] };
    const turn = await say('undo that', [], more);
    // A model would find something to do all the same.
    expect(asked).toEqual([]);
    expect(turn.state).toMatchObject({ phase: 'done', rounds: [], steps: [] });
    expect(turn.state.say).toBe(
      'Those changes are from an earlier session, so they can’t be undone here any more. Say how it should be, and I’ll change it. If they were tracked, you can still reject them in Word, under Review.',
    );
    expect(textsOf(doc)).toEqual(['Terms', long]);
    // Said otherwise, the model decides, and knows that much.
    await say('Say 21 days again', [{ think: 'x', say: 'Which one?', changes: [] }], more);
    expect(asked).toHaveLength(1);
  });

  it('goes on by itself while there is something left', async () => {
    const { doc, say, asked } = talk(['# Plan']);
    const turn = await say('Write three chapters', [
      {
        think: 'x',
        say: 'The first one.',
        changes: [{ op: 'insert', at: 'end', text: '## One\nText.' }],
        more: 'chapters two and three',
      },
      {
        think: 'x',
        say: 'And the others.',
        changes: [{ op: 'insert', at: 'end', text: '## Two\nText.\n## Three\nText.' }],
      },
    ]);
    expect(asked[1]).toContain('STILL TO DO\nchapters two and three');
    expect(asked[1]).toContain('DONE SO FAR FOR THIS REQUEST\nadded at ¶2: “One”, “Text.”');
    expect(textsOf(doc)).toEqual(['Plan', 'One', 'Text.', 'Two', 'Text.', 'Three', 'Text.']);
    expect(turn.state.rounds).toHaveLength(2);
    await turn.undo();
    expect(textsOf(doc)).toEqual(['Plan']);
  });

  it('looks at the result and has the model put right what went wrong', async () => {
    const { doc, say, asked } = talk(['# Terms', long]);
    const turn = await say('Say it with more words', [
      {
        think: 'x',
        say: 'Done.',
        changes: [{ op: 'edit', p: 2, find: 'the goods', with: 'all (the goods' }],
      },
      { think: 'x', say: '', changes: [{ op: 'edit', p: 2, find: '(the', with: 'the' }] },
    ]);
    expect(asked[1]).toContain('SEEN AFTER YOUR CHANGES\n¶2 has “(the goods');
    expect(textsOf(doc)[1]).toContain('delivers all the goods');
    expect([turn.state.say, turn.state.issues]).toEqual(['Done.', []]);
  });

  it('has what is out of order put right when that is what is asked', async () => {
    const given = ['# 1. Hygiene', long, '## 2. Storage', long, '# 4. Closing', long];
    const { doc, say, asked } = talk(given);
    const turn = await say('Fix the headings and their numbers', [
      does('Done.', { op: 'style', p: 3, style: 'Heading 1' }),
      does('Done.', { op: 'renumber' }),
    ]);
    expect(asked[1]).toContain('SEEN AFTER YOUR CHANGES\nNumbers are out of order: ¶5');
    expect(textsOf(doc)[4]).toBe('3. Closing');
    expect(turn.state.issues).toEqual([]);
    // For anything else what was wrong before is left alone.
    const other = talk(given);
    await other.say('Make the first paragraph shorter', [
      does('Done.', { op: 'edit', p: 2, find: ', and the Customer pays on receipt', with: '' }),
    ]);
    expect(other.asked).toHaveLength(1);
  });

  it('only puts right what it sees then, and does nothing else once more', async () => {
    const { doc, say } = talk(['# Terms', long]);
    await say('Add a sentence at the top', [
      does('Done.', { op: 'insert', after: 1, text: 'All (the goods come on time.' }),
      does(
        'Done.',
        { op: 'insert', after: 1, text: 'All the goods come on time.' },
        { op: 'edit', p: 2, find: '(the', with: 'the' },
      ),
    ]);
    expect(textsOf(doc)).toEqual(['Terms', 'All the goods come on time.', long]);
  });

  it('corrects what is plainly wrong, though the model overlooks it', async () => {
    const given = [
      '# Terms',
      'We recieve the goods at the the office , and pay (on receipt.',
      'Nothing is wrong here, but for a blank at its end. ',
    ];
    const { doc, say, asked } = talk(given);
    const turn = await say('Proofread it', [
      does('One misspelling.', { op: 'edit', p: 2, find: 'recieve', with: 'receive' }),
      // What nobody can put right without reading it is the model's.
      does('', { op: 'edit', p: 2, find: '(on', with: 'on' }),
    ]);
    expect(textsOf(doc).slice(1)).toEqual([
      ...['We receive the goods at the office, and pay on receipt.', given[2]],
    ]);
    expect(asked[1]).toContain('SEEN AFTER YOUR CHANGES\n¶2 has “(on receipt.”.');
    expect(turn.state.issues).toEqual([]);
    // Only what is selected, and nothing where another thing is asked for.
    const part = talk([given[1], given[1]]);
    part.doc.selected = { from: { at: 1, offset: 0 }, to: { at: 1, offset: given[1].length } };
    await part.say('Correct the spelling mistakes here', [
      does('Done.', { op: 'edit', p: 1, find: 'recieve', with: 'receive' }),
      does(''),
    ]);
    expect(textsOf(part.doc)[1]).toBe(given[1]);
    const other = talk(given);
    await other.say('Say “fetch” instead', [
      does('Done.', { op: 'edit', p: 2, find: 'recieve', with: 'fetch' }),
    ]);
    expect(textsOf(other.doc)[1]).toContain('the the office ,');
    // It has a way of its own to write signs.
    const signs = [
      '甲方负责供货,乙方负责付款.',
      '合同期为一年,到期续签.',
      '双方各执一份,自签字生效.',
    ];
    const chinese = talk([...signs, '我们们会及时付款。']);
    await chinese.say('检查错别字', [
      does('改好了。', { op: 'edit', p: 4, find: '我们们', with: '我们' }),
    ]);
    expect(textsOf(chinese.doc)).toEqual([...signs, '我们会及时付款。']);
  });

  it('says what a short request goes on with, and asks about anything else that would change', async () => {
    const { doc, say, asked } = talk([{ text: 'Plan', style: 'title' }, long, 'The end of it.']);
    const summary = 'Goods come in 14 days and are paid at once, as both of them agreed.';
    await say('Add a summary at the top', [
      does('Done.', { op: 'insert', after: 1, text: summary }),
    ]);
    const changes = [
      { op: 'edit', p: 2, find: ', as both of them agreed', with: '' },
      { op: 'edit', p: 3, find: ', and the Customer pays on receipt', with: '' },
    ];
    await say('Shorter', [does('Done.', ...changes), does('Done.', changes[0])]);
    expect(asked[1]).toContain(
      'REQUEST\nShorter\n(This goes on with what is under LAST CHANGED, ¶2. Nothing else is meant.)',
    );
    expect(textsOf(doc).slice(1, 3)).toEqual([
      ...['Goods come in 14 days and are paid at once.', long],
    ]);
  });

  it('shows only the slips that a request is about', async () => {
    const given = ['# 1. Terms', long, '', '', '# 3. Costs', 'We pay for the the goods.'];
    const { say, asked } = talk(given);
    await say('Delete the empty lines', [does('Done.', { op: 'delete', p: '3-4' })]);
    expect(asked[0]).toContain('NOTICED\nEMPTY PARAGRAPHS: ¶3–¶4\n\n');
  });

  it('takes nothing back that was made before a proposal nobody applied', async () => {
    const { doc, say, sent } = talk(['# Terms', long]);
    await say('Make it 21 days', [does('Done.', { op: 'edit', p: 2, find: '14', with: '21' })]);
    const german = 'Der Lieferant liefert in 21 Tagen, und der Kunde zahlt bei Erhalt.';
    await say(
      'Translate it into German',
      [does('Proposed.', { op: 'rewrite', p: 2, text: german })],
      { automatic: false },
    );
    const turn = await say('Back to English', [
      does('Done.', { op: 'undo' }),
      does('It is in English.'),
    ]);
    expect(textOf(sent[sent.length - 1][0])).not.toContain('"op":"undo"');
    expect([textsOf(doc)[1], turn.state.say]).toEqual([
      ...[long.replace('14', '21'), 'It is in English.'],
    ]);
  });

  it('translates only what is selected, and asks for nothing else', async () => {
    const { doc, say } = talk([long, long, 'The end of it comes with the last paragraph.']);
    doc.selected = { from: { at: 2, offset: 0 }, to: { at: 2, offset: long.length } };
    const german = 'Der Lieferant liefert in 14 Tagen, und der Kunde zahlt bei Erhalt der Ware.';
    await say('Translate it into German', [does('Done.', { op: 'rewrite', p: 2, text: german })]);
    expect(textsOf(doc).slice(0, 2)).toEqual([long, german]);
  });

  it('asks once whether longer words are to change with a term', async () => {
    const { doc, say, sent } = talk(['客户请使用客户端。']);
    const replace = { op: 'replace', find: '客户', with: '用户' };
    await say('把所有“客户”改成“用户”', [
      does('改好了。', replace),
      does('改好了。', { ...replace, except: ['客户端'] }),
    ]);
    expect(textsOf(doc)).toEqual(['用户请使用客户端。']);
    const [, again] = sent;
    expect(textOf(again[again.length - 1])).toContain(
      '“客户” is also a part of 客户端 (¶1). Where that is a word of its own, give it in except: it stays then.',
    );
  });

  it('knows paragraphs by a dash and by several numbers in what it says', async () => {
    const { say } = talk(['# Terms', long, ...Array.from({ length: 40 }, () => 'More text.')]);
    const turn = await say('What is agreed on?', [
      does('Delivery (¶1–32) in 14 days, the rest is in ¶37, 38 and 41.'),
    ]);
    expect(notes(turn)).toEqual([]);
  });

  it('has a heading made one that is still plain text, when headings are asked for', async () => {
    const bold = { look: { bold: true } };
    const { doc, say, asked } = talk(['# Terms', long, { text: 'Costs', ...bold }, long]);
    await say('Fix the headings', [
      does('Done.', { op: 'edit', p: 1, find: 'Terms', with: 'Our terms' }),
      does('Done.', { op: 'style', p: 3, style: 'Heading 1' }),
    ]);
    expect(asked[1]).toContain(
      'SEEN AFTER YOUR CHANGES\nMeant as headings, but plain text: ¶3 (Costs)',
    );
    expect(doc.info().paragraphs[2].level).toBe(1);
  });

  it('has something moved where it is wanted, though it seems to be there', async () => {
    const { doc, say, sent } = talk(['# Goals', 'A', '# Terms', 'B', '# Dates', 'C']);
    await say('Move “Dates” before “Terms”', [
      does('Done.', { op: 'move', section: 5, after: 4 }),
      does('Done.', { op: 'move', section: 5, before: 3 }),
    ]);
    expect(textsOf(doc)).toEqual(['Goals', 'A', 'Dates', 'C', 'Terms', 'B']);
    const [, again] = sent;
    expect(textOf(again[again.length - 1])).toContain('because:\n“Dates” is still behind “Terms”');
  });

  it('works through a long document part by part', async () => {
    const texts = Array.from(
      { length: 60 },
      (_, i) => `Paragraph ${i + 1} has a mistke. ${FILLER}`,
    );
    const { doc, say, asked } = talk(texts, { room: 6000 });
    const correct = (message: string) => {
      const shown = [...message.matchAll(/^¶(\d+) Paragraph \d+ has a mistke/gm)].map(([, p]) =>
        Number(p),
      );
      return {
        ...{ think: 'x', say: 'I corrected “mistke”.', next: true },
        changes: [...new Set(shown)].map((p) => ({
          op: 'edit',
          p,
          find: 'mistke',
          with: 'mistake',
        })),
      };
    };
    const turn = await say('Proofread this document', [correct, correct, correct]);
    expect(asked.map((one) => /PART \d+ of about \d+/.exec(one)?.[0])).toEqual([
      ...['PART 1 of about 3', 'PART 2 of about 3', 'PART 3 of about 3'],
    ]);
    expect(kinds(turn).filter((kind) => kind === 'part')).toHaveLength(3);
    expect(textsOf(doc).filter((text) => text.includes('mistke'))).toEqual([]);
    expect(turn.state.phase).toBe('done');
  });

  it('gathers the changes of all parts in Ask first', async () => {
    const texts = Array.from(
      { length: 40 },
      (_, i) => `Paragraph ${i + 1} has a mistke. ${FILLER}`,
    );
    const { doc, say } = talk(texts, { room: 6000, automatic: false });
    const answers = Array.from({ length: 2 }, () => (message: string) => ({
      ...{ think: 'x', say: 'I would correct “mistke”.' },
      changes: [
        ...new Set(
          [...message.matchAll(/^¶(\d+) Paragraph \d+ has a mistke/gm)].map(([, p]) => Number(p)),
        ),
      ].map((p) => ({ op: 'edit', p, find: 'mistke', with: 'mistake' })),
    }));
    const turn = await say('Proofread this document', answers);
    expect(turn.state.proposal?.changes).toHaveLength(40);
    expect(textsOf(doc)[0]).toContain('mistke');
    await turn.apply(turn.chosen, signal());
    expect(textsOf(doc).filter((text) => text.includes('mistke'))).toEqual([]);
  });

  it('looks up what it isn’t shown', async () => {
    const texts = Array.from({ length: 80 }, (_, i) =>
      i === 70 ? 'Termination: 30 days.' : `Text ${i} ${FILLER}`,
    );
    const { say, asked } = talk(texts, { room: 6000 });
    const turn = await say('How can it be ended?', [
      { think: 'x', say: '', changes: [], read: [{ find: 'termination' }, '¶75'] },
      { think: 'x', say: 'With 30 days’ notice (¶71).', changes: [] },
    ]);
    expect(asked[1]).toContain('YOU ASKED TO SEE\n“termination”: ¶71\n¶71 Termination: 30 days.');
    expect(asked[1]).toContain('¶75 Text 74');
    expect(turn.state.say).toContain('30 days');
  });

  it('leaves alone what the person changed while the model was thinking', async () => {
    const { doc, say } = talk(['# Terms', long, 'The end.']);
    const turn = await say('Tidy it up', [
      () => {
        doc.carryOut([
          { do: 'words', at: 3, was: 'The end.', edits: [{ from: 4, to: 7, text: 'finish' }] },
          {
            do: 'add',
            at: 1,
            side: 'before',
            was: 'Terms',
            paragraphs: [{ parts: [{ text: 'Top' }], style: { key: 'normal' } }],
          },
        ]);
        return {
          ...{ think: 'x', say: 'Done.' },
          changes: [
            { op: 'edit', p: 2, find: 'the goods', with: 'all goods' },
            { op: 'rewrite', p: 3, text: 'End.' },
          ],
        };
      },
    ]);
    expect(textsOf(doc)).toEqual([
      'Top',
      'Terms',
      long.replace('the goods', 'all goods'),
      'The finish.',
    ]);
    expect(notes(turn)).toEqual([
      'Not done: Terms: “The end” → “End”. You changed it in the meantime.',
    ]);
  });

  it('says so when the document is another one, or can’t be edited', async () => {
    const locked = talk(documentWith(['A text.'], { locked: true }));
    await expect(
      locked.say('Shorter', [
        { think: 'x', say: 'Done.', changes: [{ op: 'rewrite', p: 1, text: 'Text.' }] },
      ]),
    ).rejects.toThrow('can’t be edited');
    const { doc, say } = talk(['A text.']);
    const overview = doc.overview.bind(doc);
    let reads = 0;
    doc.overview = async () => ({ ...(await overview()), ...(reads++ && { id: 'other' }) });
    await expect(
      say('Shorter', [
        { think: 'x', say: 'Done.', changes: [{ op: 'rewrite', p: 1, text: 'Text.' }] },
      ]),
    ).rejects.toThrow('Another document is in front');
  });

  it('keeps what others had tracked, and settles it only when asked to', async () => {
    const doc = documentWith([long], { author: 'Ben' });
    await carry(doc, [{ do: 'words', at: 1, was: long, edits: [{ from: 0, to: 3, text: 'Our' }] }]);
    const { say } = talk(doc);
    const settle = { think: 'x', say: 'Accepted.', changes: [{ op: 'settle', do: 'accept' }] };
    const asks = await say('Make it nicer', [settle]);
    expect(asks.state).toMatchObject({ phase: 'waiting', asks: { kind: 'settled', count: 2 } });
    await say('Accept all tracked changes', [settle]);
    expect([doc.info().tracked, textsOf(doc)[0].slice(0, 3)]).toEqual([0, 'Our']);
  });

  it('is told of slips only where they are of interest', async () => {
    const given = ['# Plan', 'In the the end.', 'Fine.'];
    const { say, asked } = talk(given);
    await say('Add a sentence about June', [
      does('Done.', { op: 'insert', after: 3, text: 'June is next.' }),
    ]);
    expect(asked[0]).not.toContain('NOTICED');
    await say('Proofread it', [does('Done.', { op: 'tidy', do: ['repeated'] })]);
    expect(asked[1]).toContain('NOTICED\nWORDS TWICE: ¶2 (the the)');
  });

  it('wants a comment for each remark, on the words it is about', async () => {
    const text = `1. How long is that? ${'It may be a week or a year. '.repeat(5)}\n2. Who pays?`;
    const { say, asked, doc } = talk(['# Terms', 'Within a reasonable time.', 'Somebody pays.']);
    const turn = await say('Put these questions into the document as comments', [
      does('Done.', { op: 'comment', p: 1, text }),
      does(
        'Done.',
        { op: 'comment', p: 2, on: 'reasonable', text: 'How long is that?' },
        { op: 'comment', p: 3, on: 'Somebody', text: 'Who pays?' },
      ),
    ]);
    expect(asked[1]).toContain('This comment has several remarks in it.');
    expect(doc.info().comments.map(({ on }) => on)).toEqual(['reasonable', 'Somebody']);
    expect(kinds(turn)).toContain('returned');
  });

  it('puts comments back that it took out, and says whose they are now', async () => {
    const doc = documentWith(['# Terms', 'Within a reasonable time.'], { author: 'Ben' });
    await carry(doc, [
      {
        ...{ do: 'comment', at: 2, was: 'Within a reasonable time.', text: 'How long?' },
        part: { from: 9, to: 19 },
      },
    ]);
    doc.author = 'You';
    const { say } = talk(doc);
    const turn = await say('Delete the comments', [
      does('Done.', { op: 'delete', comment: 'all' }),
    ]);
    expect(doc.info().comments).toEqual([]);
    await turn.undo();
    expect(doc.info().comments).toMatchObject([{ on: 'reasonable', text: 'How long?', at: 2 }]);
    expect(whatStays(turn.state.undone!)).toBe(
      'The comments that were deleted are back, but under your name.',
    );
  });

  it('takes nothing back that nobody spoke of', async () => {
    const { doc, say, sent } = talk(['# Plan', 'One.']);
    await say('Add a paragraph', [does('Done.', { op: 'insert', after: 2, text: 'Two.' })]);
    // What it gave before wasn't applied, and it takes it for done.
    await say('Make it friendlier', [
      does('Done.', { op: 'undo' }, { op: 'edit', p: 2, find: 'One', with: 'Hello, one' }),
      does('Done.', { op: 'edit', p: 2, find: 'One', with: 'Hello, one' }),
    ]);
    expect(textsOf(doc)).toEqual(['Plan', 'Hello, one.', 'Two.']);
    expect(JSON.stringify(sent[1][0])).not.toContain('"undo"');
    await say('No, not like that: put it back', [does('Done.', { op: 'undo' })]);
    expect(textsOf(doc)).toEqual(['Plan', 'One.', 'Two.']);
  });

  it('says ¶13 for what only the model calls paragraph 13', async () => {
    const texts = Array.from({ length: 14 }, (_, i) => `Text ${i + 1} is here.`);
    const { say } = talk(texts);
    const answer = 'It is in paragraph 13, and in paragraphs 5 to 7. The second one says more.';
    const first = await say('Where is it?', [{ think: 'x', say: answer, changes: [] }]);
    expect(first.state.say).toBe('It is in ¶13, and in ¶5–¶7. The second one says more.');
    const second = await say('第3段说了什么？', [
      { think: 'x', say: '第3段说的是期限，第 13 条说的是金额。', changes: [] },
    ]);
    expect(second.state.say).toBe('第3段说的是期限，¶13说的是金额。');
    expect(withPlaces('第99条没有，第2至第4段有。', '', texts)).toBe('第99条没有，¶2–¶4有。');
    const clause = talk(['见第2条。', '第2条 期限']);
    const own = await clause.say('有期限吗？', [{ think: 'x', say: '有，见第2条。', changes: [] }]);
    expect(own.state.say).toBe('有，见第2条。');
  });

  it('tells the model what is tracked, when that is what is asked', async () => {
    const doc = documentWith(['# Terms', long, 'Old.', 'The end.'], { author: 'Ben' });
    await carry(doc, [
      { do: 'words', at: 2, was: long, edits: [{ from: 39, to: 41, text: '21' }] },
      { do: 'remove', at: 3, was: ['Old.'] },
    ]);
    const { say, asked } = talk(doc);
    await say('What did Ben change?', [{ think: 'x', say: '14 is 21 now (¶2).', changes: [] }]);
    expect(asked[0]).toContain(
      'TRACKED CHANGES THAT ARE THERE\n¶2: Ben deleted “14”; Ben added “21”\nbefore ¶3: Ben deleted “Old.”',
    );
    await say('Make it shorter', [
      does('Done.', { op: 'edit', p: 3, find: 'The end', with: 'End' }),
    ]);
    expect(asked[1]).not.toContain('TRACKED CHANGES THAT ARE THERE');
  });

  it('goes back to what was proposed when they want it in another way', async () => {
    const { say, asked } = talk(['# Terms', long], { automatic: false });
    const step = { op: 'rewrite', p: 2, text: 'Goods in 14 days, payment on receipt.' };
    await say('Make the paragraph shorter', [does('Shorter.', step)]);
    await say('Yes, but keep the names', [
      does('Done.', { ...step, text: 'The Supplier delivers in 14 days, the Customer pays then.' }),
    ]);
    expect(asked[1]).toContain(`YOU PROPOSED, AND IT WASN’T APPLIED\n[${JSON.stringify(step)}]`);
  });

  it('wants comments answered that it dealt with', async () => {
    const doc = documentWith(['# Terms', long], { author: 'Ben' });
    await carry(doc, [{ do: 'comment', at: 2, was: long, text: 'Make this 21 days.' }]);
    const [{ id }] = doc.info().comments;
    const { say, asked } = talk(doc);
    const edit = { op: 'edit', p: 2, find: '14', with: '21' };
    await say('Deal with the comments', [
      does('Done.', edit),
      does('Done.', edit, { op: 'reply', comment: id, text: 'It is 21 days now.' }),
    ]);
    expect(asked[1]).toContain(`Say with reply what was done about ${id}`);
    expect(doc.info().comments[0].replies).toMatchObject([{ text: 'It is 21 days now.' }]);
  });

  it('takes comments out that it dealt with where they can’t be answered', async () => {
    const doc = documentWith(['# Terms', long], { author: 'Ben', plainComments: true });
    await carry(doc, [{ do: 'comment', at: 2, was: long, text: 'Make this 21 days.' }]);
    const [{ id }] = doc.info().comments;
    const { say, asked, sent } = talk(doc);
    const edit = { op: 'edit', p: 2, find: '14', with: '21' };
    await say('Deal with the comments', [
      does('Done.', edit),
      does('Done.', edit, { op: 'delete', comment: id }),
    ]);
    expect(textOf(sent[0][0])).not.toMatch(/"op":"(?:reply|resolve)"|with reply/);
    expect(textOf(sent[0][0])).toContain('{"op":"delete","comment":"c1"}');
    expect(asked[1]).toContain(`Take out with delete those of ${id} that are dealt with`);
    expect(doc.info().comments).toEqual([]);
  });

  it('thanks without asking the model', async () => {
    const { say, asked } = talk(['A']);
    const turn = await say('Thanks!');
    expect([turn.state.phase, asked]).toEqual(['done', []]);
    expect(turn.state.say).not.toBe('');
  });
});
