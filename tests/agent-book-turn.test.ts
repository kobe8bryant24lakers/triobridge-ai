import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { BookTurn, type TurnOptions, type TurnState } from '../src/agent/book/turn';
import { changeText } from '../src/agent/book/wording';
import { ModelError } from '../src/core/model-client';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import type { MemoryWorkbook } from '../src/workbook/memory';
import type { Entry } from '../src/workbook/types';
import { bookWith, rows, shown, stateOf, written, type SheetsGiven } from './helpers/book';

beforeEach(() => setUiLanguage('en'));
afterEach(() => setUiLanguage('zh-CN'));

const shops = (): SheetsGiven => ({
  Shops: [
    ['Shop', 'Revenue', 'Cost', 'Visits'],
    ['Mitte', 1200, 900, 300],
    ['Nord', 800, 700, 0],
    ['West', 500, 450, 100],
  ],
  Notes: [['All', '=SUM(Shops!B2:B4)']],
});
type Answer = object | string | Error | ((messages: ChatMessage[]) => object | string);

/** Runs a turn against answers given one after the other. */
async function run(
  words: string,
  answers: Answer[],
  {
    automatic = true,
    book = bookWith(shops()),
    before = [],
    meanwhile,
    ...more
  }: Partial<TurnOptions> & {
    book?: MemoryWorkbook;
    before?: BookTurn[];
    meanwhile?: (book: MemoryWorkbook) => void;
  } = {},
) {
  const asked: ChatMessage[][] = [];
  const states: TurnState[] = [];
  const queue = [...answers];
  const stop = new AbortController();
  const turn = new BookTurn({
    ...{ words, automatic, access: book, turns: before.map((one) => one.past()), earlier: before },
    context: { materials: [], includeImages: false },
    request: async (messages) => {
      asked.push(structuredClone(messages));
      const next = queue.shift();
      if (!next) throw new Error('The model was asked once too often.');
      if (next instanceof Error) throw next;
      const answer = typeof next === 'function' ? next(messages) : next;
      meanwhile?.(book);
      return typeof answer === 'string' ? answer : JSON.stringify(answer);
    },
    onChange: (state) => states.push(state),
    ...more,
  });
  await turn.run(stop.signal);
  const said = (i: number) => String(asked[i].slice(-1)[0].content);
  const notes = () => turn.state.omitted.map((note) => note());
  const { state } = turn;
  return { turn, book, before, asked, said, states, state, notes, left: queue.length };
}
const signal = () => new AbortController().signal;
const margin = {
  ...{ op: 'column', table: 'Shops', name: 'Margin', format: 'percent' },
  formula: '=(B2-C2)/B2',
};

describe('a question about the workbook', () => {
  it('is answered from the cells, and nothing is changed', async () => {
    const { state, asked, said, book } = await run('Which shop sells most?', [
      { think: 'You want one name.', say: 'Mitte, with 1,200 (Shops!B2).', changes: [] },
    ]);
    expect(state).toMatchObject({ phase: 'done', say: 'Mitte, with 1,200 (Shops!B2).' });
    expect(state.steps).toMatchObject([
      { kind: 'read', sheets: 2, cells: 18, selected: 'A1' },
      { kind: 'thought', text: 'You want one name.' },
    ]);
    expect(asked[0][0].content).toContain('inside Excel');
    expect(said(0)).toContain('REQUEST\nWhich shop sells most?');
    expect(said(0)).toContain('2 | Mitte | 1200 | 900 | 300');
    expect(said(0)).toContain('SELECTED\nShops!A1, in the table Shops!A1:D4');
    expect(book.log).toEqual([]);
  });

  it('can need figures that are worked out here first', async () => {
    const { state, said } = await run('What do the shops with visits sell together?', [
      {
        ...{ think: 'I add them up.', say: '', changes: [] },
        read: [
          { from: 'Shops', show: 'sum Revenue', where: { column: 'Visits', above: 0 } },
          'Notes!A1:B1',
        ],
      },
      { think: 'There it is.', say: 'They sell 1,700.', changes: [] },
    ]);
    expect(said(1)).toContain('YOU ASKED TO SEE\n{"from":"Shops"');
    expect(said(1)).toContain('sum Revenue\n1700');
    expect(said(1)).toContain('Notes!A1:B1\n1 | All | 2500');
    expect(state.steps.map(({ kind }) => kind)).toEqual(['read', 'thought', 'looked', 'thought']);
    expect(state.say).toBe('They sell 1,700.');
  });

  it('is over when the model asks for what it was shown', async () => {
    const wanted = { from: 'Shops', by: 'Shop', show: 'max Revenue', sort: '-Revenue' };
    const { state, asked, left } = await run('Which shop sells most?', [
      { say: 'Nord, with 2,000.', changes: [], read: [wanted] },
      { say: 'Mitte, with 1,200.', changes: [], read: [wanted] },
    ]);
    expect([asked.length, left]).toEqual([2, 0]);
    expect(state).toMatchObject({ phase: 'done', say: 'Mitte, with 1,200.' });
    // Asked for in another way it is the same: a list of tables, or its parts in another order.
    const all = { from: ['Shops', 'Notes'], show: 'count' };
    const each = ['Shops', 'Notes'].map((from) => ({ show: 'count', from }));
    const twice = await run('Which shop sells most?', [
      { say: '', changes: [], read: [all] },
      { say: 'Mitte, with 1,200.', changes: [], read: each },
    ]);
    expect(twice.asked).toHaveLength(2);
    expect(twice.state.say).toBe('Mitte, with 1,200.');
    // Without an answer it has to give one.
    const silent = await run('Which shop sells most?', [
      { say: '', changes: [], read: ['Shops!A1:B2'] },
      { say: '', changes: [], read: ['Shops!A1:B2'] },
      { say: 'Mitte.', changes: [] },
    ]);
    expect(silent.said(2)).toContain('You have been shown all you ask for');
    expect(silent.state.say).toBe('Mitte.');
  });

  it('goes back when the model only says what it is going to do', async () => {
    const view = { op: 'view', sheet: 'Shops', filter: true };
    const { state, said } = await run('Which shop sells most?', [
      { say: 'I will add filters, so that you can sort by revenue.', changes: [view] },
      { say: 'Mitte, with 1,200 (Shops!B2).', changes: [] },
    ]);
    expect(said(1)).toContain('This is a question');
    expect(state).toMatchObject({ phase: 'done', say: 'Mitte, with 1,200 (Shops!B2).' });
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['question'] }, {}]);
    // A summary that it would make is what it has to see to answer.
    const made = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Totals' };
    const compared = await run('Compare the shops', [
      { say: 'I’ve created a sheet that compares them.', changes: [made] },
      { say: 'Mitte sells most with 1,200, West least with 500.', changes: [] },
    ]);
    expect(compared.asked[1]).toHaveLength(2);
    expect(compared.said(1)).toContain('Shop | sum Revenue\nMitte | 1200\nNord | 800\nWest | 500');
    expect(compared.state.steps.map(({ kind }) => kind)).toEqual([
      ...['read', 'thought', 'looked', 'thought'],
    ]);
    expect(compared.book.log).toEqual([]);
    // Shown the figures it has to answer, even when it wants to make a sheet of them.
    const late = await run('Compare the shops', [
      { say: 'I’ve created a sheet that compares them.', changes: [made] },
      { say: 'I’ve created the sheet “Totals”.', changes: [made] },
      { say: 'Mitte sells most with 1,200, West least with 500.', changes: [] },
    ]);
    expect(late.said(2)).toContain('This is a question');
    expect(late.state).toMatchObject({
      phase: 'done',
      say: 'Mitte sells most with 1,200, West least with 500.',
    });
    // What it says besides that is the answer.
    const both = {
      say: 'I’ve created the sheet “Totals”.\n\nMitte sells most with 1,200, West least with 500.',
      changes: [made],
    };
    const kept = await run('Compare the shops', [both, both, both]);
    expect(kept.state).toMatchObject({
      phase: 'waiting',
      say: 'Mitte sells most with 1,200, West least with 500.',
    });
    // Where it insists, the sheet waits for a click, and nothing says that it is there.
    const insists = { say: 'I’ve created a sheet that compares them.', changes: [made] };
    const { state: waits } = await run('Compare the shops', [insists, insists, insists]);
    expect(waits).toMatchObject({ phase: 'waiting', say: '', asks: { kind: 'question' } });
  });

  it('is shown the order that it wants to sort for, and answers then', async () => {
    const sort = { op: 'sort', table: 'Shops', by: [{ column: 'Revenue', descending: true }] };
    const { state, said, asked, book } = await run('Which two shops sell most?', [
      {
        say: 'I’ve sorted the table by revenue. First comes Nord.',
        changes: [{ ...sort, first: 2 }],
      },
      { say: 'Mitte with 1,200 and Nord with 800.', changes: [] },
    ]);
    expect(said(1)).toContain('Row | Shop | Revenue');
    expect(said(1)).toContain('2 | Mitte | 1200');
    expect(said(1)).toContain('… and 1 more');
    expect(asked[1]).toHaveLength(2);
    expect(state).toMatchObject({ phase: 'done', say: 'Mitte with 1,200 and Nord with 800.' });
    expect(book.log).toEqual([]);
  });

  it('goes back once more when it was shown something new and still only announces', async () => {
    const clean = { op: 'clean', range: 'Shops!Shop', do: ['upper'] };
    const plan = {
      say: '先把门店名统一成大写，然后按收入排序，就能看出哪家最好。',
      changes: [clean],
    };
    const { state, left } = await run('哪家门店卖得最好？', [
      plan,
      { say: '', changes: [], read: [{ from: 'Shops', sort: '-Revenue', first: 1 }] },
      plan,
      { say: 'Mitte，1,200。', changes: [] },
    ]);
    expect(left).toBe(0);
    expect(state).toMatchObject({ phase: 'done', say: 'Mitte，1,200。' });
  });

  it('is answered from what it asked to see after it went back', async () => {
    const { said, asked, state } = await run('Which shop sells most?', [
      {
        say: 'I will look it up in the table.',
        changes: [{ op: 'view', sheet: 'Shops', filter: true }],
      },
      { say: '', changes: [], read: [{ from: 'Shops', sort: '-Revenue', first: 1 }] },
      { say: 'Mitte, with 1,200.', changes: [] },
    ]);
    expect(said(1)).toContain('This is a question');
    // The request with what it wanted to see, and nothing of the first try.
    expect(asked[2]).toHaveLength(2);
    expect(said(2)).toContain('YOU ASKED TO SEE');
    expect(state.say).toBe('Mitte, with 1,200.');
    // What had to be put right is still to be: it comes after what it is shown.
    const bold = (range: string) => ({ op: 'format', range, bold: true });
    const other = await run('Make the shops bold', [
      { say: 'Bold.', changes: [bold('Nowhere!A1')] },
      { say: '', changes: [], read: ['Shops!A1:A4'] },
      { say: 'Bold.', changes: [bold('Shops!A2:A4')] },
    ]);
    expect(other.asked[2]).toHaveLength(6);
    expect(other.said(2)).toContain('is there now, under YOU ASKED TO SEE');
  });

  it('goes back when it says that something was made', async () => {
    const { state, said, notes } = await run('Which shop sells most?', [
      { say: 'I have created a sheet that ranks the shops.', changes: [] },
      { say: 'Mitte, with 1,200 (Shops!B2).', changes: [] },
    ]);
    expect(said(1)).toContain('This is a question');
    expect(state).toMatchObject({ phase: 'done', say: 'Mitte, with 1,200 (Shops!B2).' });
    expect(notes()).toEqual([]);
  });

  it('goes back when a figure is from nowhere', async () => {
    const { state, said, notes } = await run('What is the average revenue?', [
      { say: 'It is 912.', changes: [] },
      { say: 'It is 833.33.', changes: [], read: [] },
    ]);
    expect(said(1)).toContain('in no cell, file or message: 912');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['unknown'] }, {}]);
    // Neither is any better: the first one counts, with a word of warning.
    expect(state.say).toBe('It is 912.');
    expect(notes()).toEqual(['Please check: 912 is in none of the cells, files and messages.']);
  });

  it('is answered from what it asked for, without the figures that were wrong', async () => {
    const { state, asked, notes } = await run('What is the average revenue?', [
      { say: 'It is 912.', changes: [] },
      { say: 'I look it up.', changes: [], read: [{ from: 'Shops', show: 'average Revenue' }] },
      { say: 'It is 833.33.', changes: [] },
    ]);
    expect(asked[2].map(({ role }) => role)).toEqual(['system', 'user']);
    expect(String(asked[2][1].content)).toContain('average Revenue\n833.333333333');
    expect(state.say).toBe('It is 833.33.');
    expect(notes()).toEqual([]);
  });

  it('is in the language of the request, which is said last', async () => {
    const { said } = await run('哪家店卖得最好？', [{ say: 'Mitte，1,200。', changes: [] }]);
    expect(said(0)).toMatch(/\(Write think and say in Chinese\. .*\)$/);
    const other = await run('Welcher Laden verkauft am meisten?', [{ say: 'Mitte.', changes: [] }]);
    expect(other.said(0)).toMatch(/\(Write think and say in the language of the request\. .*\)$/);
  });

  it('may bring up a change, which waits for a click', async () => {
    const { turn, state, book } = await run('Is there a margin column?', [
      { say: 'No. I can add one.', changes: [margin] },
    ]);
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'question' } });
    expect(book.log).toEqual([]);
    await turn.apply(turn.chosen, signal());
    expect(shown(book, 'E1:E2')).toEqual([['Margin'], [0.25]]);
  });
});

describe('changes to the workbook', () => {
  it('are made at once in Auto-edit, and taken back exactly', async () => {
    const book = bookWith(shops());
    const before = stateOf(book);
    const { turn, state } = await run(
      'Add the margin and show it',
      [
        {
          say: 'Each shop has its margin now.',
          changes: [
            margin,
            { op: 'chart', data: 'Shops', labels: 'Shop', values: ['Margin'], title: 'Margin' },
          ],
        },
      ],
      { book },
    );
    expect(state).toMatchObject({ phase: 'done', say: 'Each shop has its margin now.' });
    expect(state.rounds).toMatchObject([{ changes: [{ kind: 'column' }, { kind: 'chart' }] }]);
    expect(state.steps[state.steps.length - 1]).toEqual({ kind: 'made', changes: 2, issues: 0 });
    expect(book.info().sheets[0].charts).toMatchObject([{ title: 'Margin' }]);
    expect(turn.canUndo).toBe(true);
    await turn.undo();
    expect(turn.state.undone).toEqual({ left: 0, stays: [] });
    expect(stateOf(book)).toEqual(before);
    expect(turn.canUndo).toBe(false);
  });

  it('wait in Ask first, and only those are made that are ticked', async () => {
    const { turn, book, said } = await run(
      'Tidy this up',
      [
        {
          say: 'I would do three things.',
          changes: [
            { op: 'format', range: 'Shops!A1:D1', bold: true },
            { op: 'column', name: 'Profit', formula: '=B2-C2' },
            { op: 'sort', table: 'Shops', by: 'Profit descending' },
          ],
          more: 'the other sheet',
        },
        { say: 'The notes, too.', changes: [{ op: 'format', range: 'Notes!A1', bold: true }] },
      ],
      { automatic: false },
    );
    expect(turn.state).toMatchObject({ phase: 'waiting', asks: undefined });
    expect(book.log).toEqual([]);
    turn.leave(['c1', 'c3']);
    expect(turn.chosen).toEqual(['c2']);
    await turn.apply(turn.chosen, signal());
    expect(shown(book, 'A2:E2')).toEqual([['Mitte', 1200, 900, 300, 300]]);
    expect(turn.state).toMatchObject({ phase: 'waiting', say: 'The notes, too.' });
    expect(said(1)).toContain('DONE SO FAR FOR THIS REQUEST\nnew column “Profit” in Shops!E1:E4');
    expect(said(1)).toContain('left out by the person: looks of Shops!A1:D1: bold');
    expect(said(1)).toContain('STILL TO DO\nthe other sheet');
    turn.discard();
    expect(turn.state).toMatchObject({ phase: 'done', discarded: true });
    expect(turn.past()).toMatchObject({
      places: ['the column “Profit”, Shops!E1:E4'],
      proposed: expect.stringContaining('Notes!A1'),
    });
  });

  it('are told when they need one that was left out', async () => {
    const { turn, book, notes } = await run(
      'Add the profit, and a chart of it',
      [
        {
          say: 'Two things.',
          changes: [
            { op: 'column', name: 'Profit', formula: '=B2-C2' },
            { op: 'format', range: 'A1:D1', bold: true },
            { op: 'chart', data: 'Shops', values: ['Profit'], title: 'Profit' },
          ],
        },
      ],
      { automatic: false },
    );
    turn.leave(['c1']);
    await turn.apply(turn.chosen, signal());
    expect(book.info().sheets[0].charts).toEqual([]);
    expect(turn.state.rounds[0].changes.map(({ kind }) => kind)).toEqual(['format']);
    expect(notes()).toEqual([
      'Not done: Shops: column chart “Profit”. It needs a change that you left out.',
    ]);
  });

  it('are made with all the operations that went into them', async () => {
    // Values for a row that the same answer puts in, and the place for a new column.
    const row = [
      { op: 'insert', rows: '3:3' },
      { op: 'set', range: 'Shops!A3:B3', values: [['Ost', 600]] },
    ];
    const made = await run('Add Ost with 600', [{ say: 'Done.', changes: row }]);
    expect(shown(made.book, 'A2:B5')).toEqual([
      ...[
        ['Mitte', 1200],
        ['Ost', 600],
      ],
      ...[
        ['Nord', 800],
        ['West', 500],
      ],
    ]);
    const column = [
      { op: 'insert', columns: 'B:B' },
      { op: 'column', table: 'Shops', name: 'City', value: 'Berlin' },
      { op: 'format', range: 'A1', bold: true },
    ];
    // Also when some other change is left out, or the workbook has changed since.
    const asks = await run('Add the city, Berlin', [{ say: 'Done.', changes: column }], {
      automatic: false,
    });
    asks.turn.leave(['c3']);
    asks.book.type('Shops!D2', 310);
    await asks.turn.apply(asks.turn.chosen, signal());
    expect(shown(asks.book, 'A1:E2')).toEqual([
      ['Shop', 'City', 'Revenue', 'Cost', 'Visits'],
      ['Mitte', 'Berlin', 1200, 900, 310],
    ]);
    const both = await run('Add Ost with 600', [{ say: 'Done.', changes: row }], {
      automatic: false,
    });
    both.book.type('Shops!D2', 310);
    await both.turn.apply(both.turn.chosen, signal());
    expect(shown(both.book, 'A3:B3')).toEqual([['Ost', 600]]);
  });

  it('go back when they would give errors, and keep what was right', async () => {
    const { state, said, book } = await run('Add revenue per visit and a chart', [
      {
        say: 'Done.',
        changes: [
          { op: 'column', table: 'Shops', name: 'Per visit', formula: '=B2/D2' },
          { op: 'chart', data: 'Shops', values: ['Revenue'], title: 'Revenue' },
        ],
      },
      {
        say: 'Each shop has its revenue per visit.',
        changes: [
          { op: 'column', table: 'Shops', name: 'Per visit', formula: '=IF(D2=0,"",B2/D2)' },
        ],
      },
    ]);
    expect(said(1)).toContain('Shops!E3 =B3/D3 gives #DIV/0!; B3 is 800; D3 is 0');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['errors'] }, {}, {}]);
    expect(shown(book, 'E1:E4')).toEqual([['Per visit'], [4], [''], [5]]);
    expect(book.info().sheets[0].charts).toHaveLength(1);
    expect(state.issues).toEqual([]);
    // Another way to do it is no part of the first one.
    const other = await run('Leave out what sells little', [
      {
        say: 'Done.',
        changes: [
          { op: 'insert', rows: '3:3', values: [['Mitte', 1200, 900, 300]] },
          { op: 'format', range: 'Shops!B2:B4', bold: true },
          { op: 'set', range: 'Nowhere!A1', value: 1 },
        ],
      },
      {
        say: 'West is gone.',
        changes: [
          { op: 'delete', table: 'Shops', where: { column: 'Revenue', below: 600 } },
          { op: 'sort', table: 'Shops', by: [{ column: 'Revenue' }] },
        ],
      },
    ]);
    expect(shown(other.book, 'A2:A5')).toEqual([['Nord'], ['Mitte'], [null], [null]]);
  });

  it('go back once when a formula gives nothing in any row', async () => {
    const book = () =>
      bookWith({
        Teams: [
          ['Team', 'Cost'],
          ['Sales', '=SUMIFS(Costs!B$2:B$5,Costs!A$2:A$5,A2)'],
          ['Office', '=SUMIFS(Costs!B$2:B$5,Costs!A$2:A$5,A3)'],
        ],
        Costs: [
          ['Team', 'Amount'],
          ['Sales', 10],
          ['Sales', 20],
          ['Office', 5],
          ['Office', 9],
        ],
      });
    const column = (criterion: string) => ({
      ...{ op: 'column', table: 'Teams', name: 'Average' },
      formula: `=IFERROR(B2/COUNTIFS(Costs!A$2:A$5,${criterion}),"")`,
    });
    const {
      state,
      said,
      book: done,
    } = await run(
      'Add the average for each team',
      [
        { say: 'Added.', changes: [column('B2')] },
        { say: 'Added.', changes: [column('A2')] },
      ],
      { book: book() },
    );
    expect(said(1)).toContain('Teams!C2 =IFERROR(B2/COUNTIFS(Costs!A$2:A$5,B2),"") gives nothing');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['idle'] }, {}, {}]);
    expect(shown(done, 'C1:C3')).toEqual([['Average'], [15], [7]]);
    // It may be right, for rows that are still to be filled in.
    const empty = { op: 'column', name: 'Left', formula: '=IF(D2="","",C2-D2)' };
    const plan = bookWith({
      Plan: [
        ['Item', 'Who', 'Plan', 'Actual'],
        ['Rent', 'Ann', 9],
        ['Power', 'Ben', 5],
      ],
    });
    const kept = await run(
      'Add what is left',
      [
        { say: 'Added.', changes: [empty] },
        { say: 'Added. It fills in with the actual amounts.', changes: [empty] },
      ],
      { book: plan },
    );
    expect(kept.state.rounds).toHaveLength(1);
    expect(written(plan, 'E2:E3')).toEqual([['=IF(D2="","",C2-D2)'], ['=IF(D3="","",C3-D3)']]);
  });

  it('are told with figures that are right, or with a word of warning', async () => {
    const total = { op: 'total', table: 'Shops', show: 'sum Revenue' };
    const right = await run('Add the total', [
      { say: 'The total is 2,500, for 3 shops.', changes: [total] },
    ]);
    expect(right.notes()).toEqual([]);
    const own = { say: 'The total is 25,000, for 13 rows.', changes: [total] };
    const wrong = await run('Add the total', [own, own]);
    expect(wrong.state.say).toBe('The total is 25,000, for 13 rows.');
    expect(wrong.notes()).toEqual([
      'Please check: 25,000 is in none of the cells, files and messages.',
    ]);
  });

  it('are nothing to make where it is like that already, and that is said', async () => {
    const clean = { op: 'clean', range: 'Shops' };
    const { state, said, notes, asked } = await run('Fix the spellings', [
      { say: 'I fixed the spellings.', changes: [clean] },
      { say: 'I checked all rows: each shop is spelled in one way now.', changes: [] },
    ]);
    expect(said(1)).toContain('nothing to tidy like that');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['needless'] }, {}]);
    expect(state.say).toBe('I checked all rows: each shop is spelled in one way now.');
    expect(notes()).toEqual(['It is like that already: there was nothing to change.']);
    expect(asked).toHaveLength(2);
    // Beside something that is to be done it is no matter.
    const other = await run('Fix the spellings, and Mitte is called Center', [
      { say: 'Done.', changes: [clean, { op: 'set', range: 'A2', value: 'Center' }] },
    ]);
    expect(other.state).toMatchObject({ phase: 'done', say: 'Done.' });
    expect([other.asked.length, other.notes()]).toEqual([1, []]);
  });

  it('say which cells have something that isn’t in the list of a dropdown', async () => {
    const list = { op: 'options', range: 'Shops!A2:A4', list: ['Mitte', 'Nord'] };
    const { notes } = await run('A dropdown for the shops', [{ say: 'Done.', changes: [list] }]);
    expect(notes()).toEqual(['A4 has something that isn’t in the list, and stays as it is.']);
    // What the same answer puts right is right.
    const west = { op: 'replace', range: 'Shops!A2:A4', find: 'West', with: 'Nord' };
    const right = await run('A dropdown, and West is Nord', [
      { say: 'Done.', changes: [list, west] },
    ]);
    expect(right.notes()).toEqual([]);
  });

  it('say what another table doesn’t have, and what it has more than once', async () => {
    const book = (prices: Entry[][]) =>
      bookWith({
        Orders: [
          ['No.', 'Item', 'Units'],
          ...[
            ['D1', 'Beans', 2],
            ['D2', 'Cup', 1],
            ['D3', 'beans', 3],
            ['D4', 'Kettle', 1],
          ],
        ],
        Prices: [['Item', 'Price'], ...prices],
      });
    const add = { op: 'lookup', table: 'Orders', name: 'Price', from: 'Prices', by: 'Item' };
    const say = async (prices: Entry[][], change: object = add) => {
      const { notes, state } = await run('Add the prices', [{ say: 'Done.', changes: [change] }], {
        book: book(prices),
      });
      expect(state.phase).toBe('done');
      return notes();
    };
    // The same price twice makes no difference.
    const beans = ['Beans', 12];
    expect(await say([beans, ['Kettle', 49], ['Cup', 3], beans])).toEqual([]);
    expect(await say([beans, ['Kettle', 49], ['Mug', 4]])).toEqual([
      '“Cup” isn’t in “Prices”, so there is nothing in its rows.',
    ]);
    expect(await say([beans, ['Beans', 14]], { ...add, none: 'no price' })).toEqual([
      '“Cup”, “Kettle” aren’t in “Prices”, so their rows show “no price”.',
      '“Beans” has several rows in “Prices” that differ. The first one is taken.',
    ]);
  });

  it('go back when a rule is about the wrong column, and say what stays empty', async () => {
    const profit = () =>
      bookWith({
        S: [
          ['Month', 'Cost', 'Profit'],
          ['Jan', 5, 9],
          ['Feb', 7, -2],
          ['Mar', 6, 1],
        ],
      });
    const red = (range: string) => ({ op: 'highlight', range, when: '< 0', color: 'red' });
    const { said, state, book } = await run(
      'Color the losses red',
      [
        { say: 'Losses are red.', changes: [red('S!B2:B4')] },
        { say: 'Losses are red.', changes: [red('S!C2:C4')] },
      ],
      { book: profit() },
    );
    expect(said(1)).toContain('no cell of S!B2:B4 is like that now, and C3 is');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['idle'] }, {}, {}]);
    expect(book.sheets[0].rules).toMatchObject([{ range: 'C2:C4' }]);
    const empty = { op: 'column', name: 'Code', formula: '=IF(C2>100,"x","")' };
    const kept = await run(
      'Mark what is above 100',
      [
        { say: 'Marked.', changes: [empty] },
        { say: 'Marked.', changes: [empty] },
      ],
      { book: profit() },
    );
    expect(kept.notes()).toEqual([
      '“Code” is empty in every row for now. Check whether its formula is right.',
    ]);
  });

  it('are put right when the result has errors nobody could foresee', async () => {
    const { state, said, book } = await run('Rank the shops', [
      { say: 'Ranked.', changes: [{ op: 'column', name: 'Rank', formula: '=RANKED(B2)' }] },
      {
        say: 'Ranked with RANK.',
        changes: [{ op: 'set', range: 'Shops!E2:E4', formula: '=RANK(B2,$B$2:$B$4)' }],
      },
    ]);
    expect(said(1)).toContain('SEEN AFTER YOUR CHANGES\nShops!E2 =RANKED(B2) gives #NAME?');
    expect(shown(book, 'E2:E4')).toEqual([[1], [2], [3]]);
    // How it got there is nothing for the answer.
    expect(state).toMatchObject({ phase: 'done', say: 'Ranked.', issues: [] });
    expect(state.rounds).toHaveLength(2);
  });

  it('say what can’t be made, once the model had another try', async () => {
    const wrong = { op: 'set', range: 'Costs!A1', value: 1 };
    const right = { op: 'set', range: 'Shops!A2', value: 'Center' };
    const { book, notes, state } = await run('Mitte is called Center now', [
      { say: 'Renamed.', changes: [right, wrong] },
      { say: 'Renamed.', changes: [right, { ...wrong, range: 'Costs!A2' }] },
      { say: 'Renamed.', changes: [right, { ...wrong, range: 'Costs!A3' }] },
    ]);
    expect(shown(book, 'A2')).toEqual([['Center']]);
    expect(state.phase).toBe('done');
    expect(notes()).toEqual(['1 change couldn’t be made and was left out.']);
  });

  it('are examples where only the person knows the numbers, and that is said once', async () => {
    const budget = { op: 'sheet', name: 'Plan', headers: ['Item', 'Plan'], rows: [['Rent', 1450]] };
    const said = async (say: string, words = 'Build a budget') =>
      (await run(words, [{ say, changes: [budget] }])).notes();
    expect(await said('Here is a budget.')).toEqual([
      'The numbers on the new sheet are examples. Replace them with your own.',
    ]);
    expect(await said('Here is a budget with sample amounts.')).toEqual([]);
    expect(await said('Here is a budget.', 'Build a budget, the rent is 1,450')).toEqual([]);
  });

  it('are asked about when a new sheet has numbers that the workbook doesn’t', async () => {
    const goal = { op: 'sheet', name: 'Goals', headers: ['Shop', 'Goal'], rows: [['Mitte', 1450]] };
    const { said, notes, state } = await run('Put the goals of the shops on a new sheet', [
      { say: 'Here they are.', changes: [goal] },
      { say: 'Here they are.', changes: [goal] },
    ]);
    expect(said(1)).toContain('in no cell, file or message: 1450');
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'unknown' } });
    expect(notes()).toEqual([]);
  });

  it('are complete: what was named and is still there is asked for', async () => {
    const messy = () =>
      bookWith({
        Orders: [
          ['No.', 'Shop', 'Units'],
          [1, 'Mitte', 5],
          [1, 'mitte ', 5],
          [null, null, null],
          [2, 'Nord', 7],
          [3, 'Mitte', 2],
          [3, 'Mitte', 2],
        ],
      });
    const tidy = { op: 'clean', range: 'Orders' };
    const rest = [
      { op: 'dedupe', table: 'Orders' },
      { op: 'delete', rows: 'empty' },
    ];
    const { said, book, state } = await run(
      'Clean this up, remove duplicates and empty rows',
      [
        { say: 'Everything is tidy, and duplicates are gone.', changes: [tidy] },
        { say: 'Everything is tidy, and duplicates are gone.', changes: [tidy, ...rest] },
      ],
      { book: messy() },
    );
    expect(said(1)).toContain('Orders!3:3 and Orders!7:7 repeat other rows');
    expect(said(1)).toContain('Orders!4:4 is empty');
    expect(state.steps.map(({ kind }) => kind)).toContain('returned');
    expect(shown(book, 'A2:C5')).toEqual([
      [1, 'Mitte', 5],
      [2, 'Nord', 7],
      [3, 'Mitte', 2],
      [null, null, null],
    ]);
    // The answer that leaves out less counts, though a part of it can't be made, and what is
    // still there is said where the answer says otherwise.
    const wrong = { op: 'dedupe', table: 'Orders', by: ['Nowhere'] };
    const parts = [tidy, wrong, { op: 'delete', rows: 'empty' }];
    const some = await run(
      'Clean this up, remove duplicates and empty rows',
      [
        { say: 'Everything is tidy, and I removed the duplicates.', changes: [tidy] },
        { say: 'I removed duplicates and the empty row.', changes: parts },
        { say: 'I removed duplicates and the empty row.', changes: parts },
      ],
      { book: messy() },
    );
    expect(shown(some.book, 'A2:C7')).toEqual([
      ...[
        [1, 'Mitte', 5],
        [1, 'Mitte', 5],
        [2, 'Nord', 7],
      ],
      ...[
        [3, 'Mitte', 2],
        [3, 'Mitte', 2],
        [null, null, null],
      ],
    ]);
    expect(some.notes()).toEqual([
      '1 change couldn’t be made and was left out.',
      'Rows 3 and 6 repeat others and are still there.',
    ]);
    // It is said once: the person may want them.
    const kept = await run(
      'Clean this up, but tell me which duplicates there are',
      [
        { say: 'Rows 3 and 7 repeat others.', changes: [tidy] },
        { say: 'Rows 3 and 7 repeat others.', changes: [tidy] },
      ],
      { book: messy() },
    );
    expect(kept.state).toMatchObject({ phase: 'done' });
    expect(kept.left).toBe(0);
  });

  it('are all there is when what is left is a question to the person', async () => {
    const add = { op: 'append', table: 'Shops', rows: [{ Shop: 'Ost', Revenue: 80 }] };
    const { left, state } = await run('Add the shop Ost with 80', [
      {
        ...{ say: 'Ost is there.', changes: [add] },
        more: 'Please tell me the cost of Ost, or confirm that it stays empty.',
      },
    ]);
    expect([left, state.phase, state.say]).toEqual([0, 'done', 'Ost is there.']);
    // So is a remark on what was done.
    const { left: others } = await run('Add the shop Ost with 80', [
      {
        say: 'Ost is there.',
        changes: [add],
        more: 'I’ve added the row. Please check the figures.',
      },
    ]);
    expect(others).toBe(0);
  });

  it('refer to the numbers of other sheets, and don’t write them out', async () => {
    const book = () =>
      bookWith({
        '2025': [['Month', 'Sales'], ...['Jan', 'Feb', 'Mar', 'Apr'].map((m, i) => [m, 110 + i])],
        '2026': [['Month', 'Sales'], ...['Jan', 'Feb', 'Mar', 'Apr'].map((m, i) => [m, 210 + i])],
      });
    const written = ['Jan', 'Feb', 'Mar', 'Apr'].map((m, i) => [m, 110 + i, 210 + i]);
    const copied = { op: 'sheet', name: 'Both', headers: ['Month', '2025', '2026'], rows: written };
    const own = {
      op: 'summarize',
      from: ['2025', '2026'],
      by: 'Month',
      show: 'sum Sales',
      to: 'Both',
    };
    const { said, state } = await run(
      'Both years on a new sheet',
      [
        { say: 'Side by side.', changes: [copied] },
        { say: 'Side by side.', changes: [own] },
      ],
      { book: book() },
    );
    expect(said(1)).toContain('writes out numbers that are on 2025 and 2026');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['copied'] });
    // Numbers of its own are what a new sheet is for.
    const plan = { ...copied, rows: written.map(([m], i) => [m, i * 7, `=B${i + 2}*2`]) };
    const other = await run('A plan on a new sheet, with example numbers', [
      { say: 'The numbers are examples.', changes: [plan] },
    ]);
    expect(other.left).toBe(0);
  });

  it('are complete: a chart that was asked for is no word of the answer only', async () => {
    const sheet = { op: 'sheet', name: 'Costs', headers: ['Shop', 'Cost'], rows: [['Mitte', 900]] };
    const chart = { op: 'chart', data: 'Costs', values: ['Cost'], title: 'Cost' };
    const { said, book, state } = await run('Put the costs on a new sheet with a chart', [
      { say: 'The sheet has the costs and a chart.', changes: [sheet] },
      { say: 'The sheet has the costs and a chart.', changes: [sheet, chart] },
    ]);
    expect(said(1)).toContain('no operation makes one');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['chart'] }, {}, {}]);
    expect(book.info().sheets.flatMap(({ charts }) => charts)).toMatchObject([{ title: 'Cost' }]);
    // Where it is still missing, and the answer says that it is there, the person is told.
    const says = { say: 'I’ve added the costs and a chart.', changes: [sheet] };
    const without = await run('Put the costs on a new sheet with a chart', [says, says]);
    expect(without.notes()).toEqual(['There is no chart yet. Say “add a chart” to get one.']);
    // In Chinese it is said in other ways.
    setUiLanguage('zh-CN');
    const zh = { say: '我汇总了成本，并更新了折线图。', changes: [sheet] };
    expect((await run('把成本放到新工作表', [zh])).notes()).toEqual([
      '还没有图表。说“画一张图”就可以补上。',
    ]);
    setUiLanguage('en');
    // Whether the request asked for one or not.
    expect((await run('Put the costs on a new sheet', [says])).notes()).toHaveLength(1);
    const about = { say: 'I’ve added the costs. A chart of them would be next.', changes: [sheet] };
    expect((await run('Put the costs on a new sheet', [about])).notes()).toEqual([]);
    // It isn't asked for where it is to come next, or to go.
    for (const [words, answer] of [
      ['Add a sheet with the costs, and a chart', { changes: [sheet], more: 'the chart' }],
      [
        'Take the chart away and rename Mitte',
        { changes: [{ op: 'set', range: 'A2', value: 'x' }] },
      ],
    ] as [string, object][]) {
      const { asked } = await run(words, [
        { say: 'Done.', ...answer },
        { say: '', changes: [] },
      ]);
      expect(asked.length).toBeLessThan(3);
      expect(String(asked[1]?.slice(-1)[0].content)).not.toContain('no operation makes one');
    }
  });

  it('are complete: a total that was asked for is no word of the answer only', async () => {
    const table = { op: 'table', range: 'Shops', name: 'Shops' };
    const total = { op: 'total', table: 'Shops' };
    const { said, state, book } = await run('Add a total row at the bottom', [
      { say: 'The total row is there.', changes: [table] },
      { say: 'The total row is there.', changes: [total] },
    ]);
    expect(said(1)).toContain('asks for a total, and no operation adds anything up');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['total'] });
    expect(shown(book, 'B5')).toEqual([[2500]]);
    for (const [words, change] of [
      ['在最下面加一行合计', { op: 'set', range: 'B5', formula: '=SUM(B2:B4)' }],
      ['Put the sum of the revenue in H1', { op: 'set', range: 'H1', value: '=SUM([Revenue])' }],
      ['Make the total row bold', { op: 'format', range: 'A4:D4', bold: true }],
    ] as [string, object][])
      expect([words, (await run(words, [{ say: 'Done.', changes: [change] }])).left]).toEqual([
        words,
        0,
      ]);
  });

  it('are complete: a column that was asked for is no row', async () => {
    const rank = { op: 'column', name: 'Rank', at: 'start', formula: '=RANK([Revenue],[Revenue])' };
    const { state, said, book } = await run('Add a column with the rank at the front', [
      { say: 'Ranked.', changes: [{ op: 'insert', rows: '1:1', values: [['Rank']] }] },
      { say: 'Ranked.', changes: [rank] },
    ]);
    expect(said(1)).toContain('a new column, and no operation makes one');
    expect(said(1)).toContain('"before":"Shop"');
    expect(state.steps).toMatchObject([{}, {}, { kind: 'returned', why: ['column'] }, {}, {}]);
    expect(shown(book, 'A1:B2')).toEqual([
      ['Rank', 'Shop'],
      [1, 'Mitte'],
    ]);
    // A row is one where a row is asked for, and cells beside a table are a column as well.
    for (const [words, change] of [
      ['Put a row for the title above the first column', { op: 'insert', rows: '1:1' }],
      ['加一列备注', { op: 'set', range: 'E1:E4', values: [['备注'], [null], [null], [null]] }],
    ] as [string, object][]) {
      const { asked } = await run(words, [
        { say: 'Done.', changes: [change] },
        { say: '', changes: [] },
      ]);
      expect(asked).toHaveLength(1);
    }
  });

  it('go back when the sign of a currency was asked for and isn’t there', async () => {
    const as = (number: string) => ({ op: 'format', range: 'Shops!Revenue', number });
    const { said, state } = await run('金额加上千分位和人民币符号', [
      { say: '加好了。', changes: [as('#,##0')] },
      { say: '加好了。', changes: [as('¥#,##0')] },
    ]);
    expect(said(1)).toContain('asks for ¥, and #,##0 doesn’t show it');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['sign'] });
    for (const [words, number] of [
      ['Show the revenue in euros', '#,##0 "€"'],
      ['Format the revenue with thousands', '#,##0'],
    ])
      expect((await run(words, [{ say: 'Done.', changes: [as(number)] }])).asked).toHaveLength(1);
  });

  it('go back when they turn one label into another that nobody spoke of', async () => {
    const book = () =>
      bookWith({
        Orders: [
          ['No.', 'Region', 'Units'],
          ...[
            ['D1', 'North', 1],
            ['D2', 'South', 2],
            ['D3', 'South', 3],
            ['D4', 'north ', 4],
          ],
          ...[
            ['D5', 'Noth', 5],
            ['D6', 'North', 6],
            ['D7', 'S.', 7],
          ],
        ],
      });
    const words = 'Make the regions consistent';
    const wrong = { op: 'replace', range: 'Orders!B2:B8', find: 'South', with: 'North' };
    const {
      said,
      state,
      book: own,
    } = await run(
      words,
      [
        { say: 'Consistent.', changes: [wrong] },
        { say: 'Consistent.', changes: [wrong] },
      ],
      { book: book() },
    );
    expect(said(1)).toContain('“South” and “North” are two different values of that column');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['labels'] });
    expect(state).toMatchObject({
      phase: 'waiting',
      asks: { kind: 'labels', from: 'South', to: 'North', count: 2 },
    });
    expect(own.log).toEqual([]);
    // Spellings, slips and short forms are what it is about, and so is what the person names.
    const fine: [string, object][] = [
      [words, { op: 'clean', range: 'Orders!B2:B8', map: { 'S.': 'South', Noth: 'North' } }],
      [words, { op: 'set', range: 'Orders!B6', value: 'North' }],
      ['South belongs to North now', wrong],
      ['Correct D2: it is in the north', { op: 'set', range: 'Orders!B3', value: 'North' }],
    ];
    for (const [request, change] of fine) {
      const right = await run(request, [{ say: 'Done.', changes: [change] }], { book: book() });
      expect([request, right.state.phase]).toEqual([request, 'done']);
    }
    // The answer that leaves them alone counts, even when a part of it can't be made.
    const slip = { op: 'clean', range: 'Orders!B2:B8', map: { Noth: 'North' } };
    const nowhere = { op: 'set', range: 'Nowhere!A1', value: 1 };
    for (const [changes, rows, omitted] of [
      [[slip, nowhere], ['North', 'South', 'South', 'north ', 'North'], 1],
      [[], ['North', 'South', 'South', 'north ', 'Noth'], 0],
    ] as [object[], string[], number][]) {
      const other = await run(
        words,
        [
          { say: 'Consistent.', changes: [wrong] },
          { say: 'They are two regions.', changes },
          { say: 'They are two regions.', changes },
        ],
        { book: book() },
      );
      expect(other.state).toMatchObject({ phase: 'done', say: 'They are two regions.' });
      expect(other.state.omitted).toHaveLength(omitted);
      expect(shown(other.book, 'B2:B6').flat()).toEqual(rows);
    }
    // One cell of many, too.
    const cell = { op: 'set', range: 'Orders!B3', value: 'North' };
    const one = await run(
      words,
      [
        { say: '.', changes: [cell] },
        { say: 'No.', changes: [] },
      ],
      {
        book: book(),
      },
    );
    expect(one.said(1)).toContain('are two different values');
  });

  it('go back when a single figure would fill a whole column', async () => {
    const total = { op: 'column', table: 'Shops', name: 'Total', formula: '=SUM([Revenue])' };
    const cells = { op: 'set', range: 'F1:G1', values: [['Total', '=SUM([Revenue])']] };
    const { said, state, book } = await run('Put the total revenue next to the table', [
      { say: 'It is beside the table.', changes: [total] },
      { say: 'It is beside the table.', changes: [cells] },
    ]);
    expect(said(1)).toContain('“Total” would say the same in every row: =SUM($B$2:$B$4)');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['single'] });
    expect(written(book, 'F1:G1')).toEqual([['Total', '=SUM($B$2:$B$4)']]);
    // The same text for all, a number of the row and a share are columns.
    for (const formula of ['=ROW()-1', '=[Revenue]/SUM([Revenue])', '="open"']) {
      const own = { op: 'column', table: 'Shops', name: 'New', formula };
      const other = await run('Add a column', [{ say: 'Done.', changes: [own] }]);
      expect([formula, other.left, other.state.phase]).toEqual([formula, 0, 'done']);
    }
  });

  it('go back when they leave the selected cells for others', async () => {
    const start = () => {
      const book = bookWith(shops());
      book.selected = ['B2:C4'];
      return book;
    };
    const times = (range: string) => ({ op: 'compute', range, times: 10 });
    const { said, state, book } = await run(
      'All times 10',
      [
        { say: 'Done.', changes: [times('Shops!B2:B4'), times('Shops!D2:D4')] },
        { say: 'Done.', changes: [times('Shops!B2:C4')] },
      ],
      { book: start() },
    );
    expect(said(1)).toContain(
      'Shops!B2:C4 is selected, and this is about other cells: Shops!D2:D4',
    );
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['selection'] });
    expect(shown(book, 'B2:D2')).toEqual([[12000, 9000, 300]]);
    // All of what is selected is meant, and not a part of it.
    const part = await run(
      'All times 10',
      [
        { say: 'Done.', changes: [times('Shops!B2:B4')] },
        { say: 'Done.', changes: [times('Shops!B2:C4')] },
      ],
      { book: start() },
    );
    expect(part.said(1)).toContain('Shops!C2:C4 is selected as well, and nothing changes there');
    expect(shown(part.book, 'B2:C2')).toEqual([[12000, 9000]]);
    // It may be about something that is named, about the whole table, or about what is new.
    for (const [words, change] of [
      ['Visits times 10', times('Shops!D2:D4')],
      ['Make the whole table bold', { op: 'format', range: 'Shops!A1:D4', bold: true }],
      ['Add the profit', { op: 'column', table: 'Shops', name: 'Profit', formula: '=B2-C2' }],
    ] as [string, object][])
      expect(
        (await run(words, [{ say: 'Done.', changes: [change] }], { book: start() })).left,
      ).toBe(0);
  });

  it('go back when a condition leaves a single group that nobody asked for', async () => {
    const book = () =>
      bookWith({
        Costs: [['Month', 'Cost'], ...['Jan', 'Feb', 'Mar'].map((m, i) => [m, 10 + i])],
      });
    const all = { op: 'summarize', from: 'Costs', by: 'Month', show: 'sum Cost', to: 'By month' };
    const one = { ...all, where: { column: 'Month', is: 'Jan' } };
    const { said, state } = await run(
      'Costs by month on a new sheet',
      [
        { say: 'There they are.', changes: [one] },
        { say: 'There they are.', changes: [all] },
      ],
      { book: book() },
    );
    expect(said(1)).toContain('only takes the rows where Month is Jan');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['narrow'] });
    const asked = await run(
      'Costs of January on a new sheet',
      [{ say: 'There they are.', changes: [one] }],
      { book: book() },
    );
    expect(asked.left).toBe(0);
  });

  it('go back when nothing makes the new sheet that was asked for', async () => {
    const where = { column: 'Revenue', above: 600 };
    const { said, state } = await run('Put the shops above 600 on a new sheet', [
      { say: 'Only those are shown.', changes: [{ op: 'view', sheet: 'Shops', where }] },
      { say: 'They are there.', changes: [{ op: 'copy', from: 'Shops', where, to: 'Large' }] },
    ]);
    expect(said(1)).toContain('wants something on a new sheet, and no operation makes one');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['sheet'] });
    const rename = { op: 'rename', sheet: 'Notes', name: 'Remarks' };
    const other = await run('Give the notes sheet a new name', [{ say: '.', changes: [rename] }]);
    expect(other.left).toBe(0);
    const view = [{ say: 'Done.', changes: [{ op: 'view', sheet: 'Shops', where }] }];
    const here = await run('Show the shops above 600, but not on a new sheet', view);
    expect(here.left).toBe(0);
  });

  it('wait for the person when they write over a column that isn’t the one that was named', async () => {
    const plan = () =>
      bookWith({
        Plan: [
          ['Task', 'Start', 'Days', 'End', 'State'],
          ...[1, 2, 3].map((i) => [`T${i}`, 46022 + i, i * 2, null, 'Open']),
        ],
      });
    const wrong = { op: 'set', range: 'Plan!E2:E4', formula: '=[Start]+[Days]' };
    const answer = { say: 'The end is worked out from the start and the days.', changes: [wrong] };
    const { said, state, book } = await run('Work out the end with a formula', [answer, answer], {
      book: plan(),
    });
    // What the formula only reads isn't meant.
    expect(said(1)).toContain('is the column “State”, and you speak of “End”, which is Plan!D2:D4');
    expect(state).toMatchObject({
      phase: 'waiting',
      asks: { kind: 'other', column: 'State', named: 'End', count: 3 },
    });
    expect(book.log).toEqual([]);
    const right = { op: 'set', range: 'Plan!End', formula: '=[Start]+[Days]' };
    const other = await run(
      'Work out the end with a formula',
      [answer, { ...answer, changes: [right] }],
      { book: plan() },
    );
    expect(other.state.phase).toBe('done');
    expect(shown(other.book, 'D2:E2')).toEqual([[46025, 'Open']]);
  });

  it('wait for the person when a column that nobody spoke of becomes something else', async () => {
    const book = () =>
      bookWith({
        Orders: [
          ['No.', 'Customer', 'Units', 'Price', 'Amount'],
          ...['Ann Berg', 'Tom Weber', 'Lea Koch'].map((name, i) => [
            ...[`D${i + 1}`, name, 2, 10 + i],
            `=C${i + 2}*D${i + 2}`,
          ]),
        ],
      });
    const words = 'Split the names of the people in two';
    const first = '=LEFT([Customer],FIND(" ",[Customer])-1)';
    const add = { op: 'column', table: 'Orders', name: 'First', formula: first };
    const over = { op: 'set', range: 'Orders!E2:E4', formula: first };
    const answer = { say: 'Split.', changes: [add, over] };
    const { said, state, book: own } = await run(words, [answer, answer], { book: book() });
    expect(said(1)).toContain(
      'writes over the column “Amount” (Orders!E2:E4), and nobody spoke of it',
    );
    expect(state).toMatchObject({
      phase: 'waiting',
      asks: { kind: 'other', column: 'Amount', count: 3 },
    });
    expect(own.log).toEqual([]);
    // When it puts its own columns right, too.
    const unknown = { ...add, formula: '=FIRSTNAME([Customer])' };
    const repair = await run(
      words,
      [
        { say: 'Split.', changes: [unknown] },
        { say: 'Split.', changes: [{ ...over, range: 'Orders!F2:F4' }, over] },
      ],
      { book: book() },
    );
    expect(repair.state).toMatchObject({ phase: 'waiting', asks: { kind: 'other', count: 3 } });
    expect(written(repair.book, 'E2')).toEqual([['=C2*D2']]);
    // A formula that is put right stays about the same cells, and what is named is meant.
    for (const [request, change] of [
      ['Fix this', { ...over, formula: '=IFERROR(C2*D2,0)' }],
      ['Put the first names into the amounts', over],
    ] as [string, object][]) {
      const right = await run(request, [{ say: 'Done.', changes: [change] }], { book: book() });
      expect([request, right.state.phase]).toEqual([request, 'done']);
    }
  });

  it('go back when they are about another column than what is said', async () => {
    const book = () =>
      bookWith({
        Orders: [
          ['No.', 'Item', 'Units', 'Price'],
          ['D1', 'Beans', 12, null],
          ['D2', 'Filters', 150, null],
        ],
        Prices: [
          ['Item', 'Price'],
          ['Beans', 88],
          ['Filters', 25],
        ],
      });
    const formula = '=VLOOKUP([Item],Prices!$A$2:$B$3,2,FALSE)';
    const words = 'Bring the prices into the orders';
    const say = 'Each order has its price now.';
    const right = { say, changes: [{ op: 'set', range: 'Orders!Price', formula }] };
    const {
      state,
      said,
      book: own,
    } = await run(
      words,
      [{ say, changes: [{ op: 'set', range: 'Orders!C2:C3', formula }] }, right],
      { book: book() },
    );
    expect(said(1)).toContain(
      'Orders!C2:C3 is the column “Units”, and you speak of “Price”, which is Orders!D2:D3',
    );
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['other'] });
    expect(shown(own, 'C2:D3')).toEqual([
      [12, 88],
      [150, 25],
    ]);
    // Called by its name it is the one that is meant, and so is one that is spoken of.
    expect((await run(words, [right], { book: book() })).asked).toHaveLength(1);
    const units = { op: 'compute', range: 'Orders!C2:C3', times: 2 };
    const twice = [{ say: 'The units are doubled; the price stays.', changes: [units] }];
    expect((await run('Double the units', twice, { book: book() })).asked).toHaveLength(1);
  });

  it('may come at the third try, when the second one only names something wrong', async () => {
    const sort = (table: string) => ({ op: 'sort', table, by: ['-Revenue'] });
    const { said, state, book } = await run('Sort by revenue, the smallest last', [
      { say: 'I’ve sorted the table.', changes: [] },
      { say: 'I’ve sorted the table.', changes: [sort('Sales')] },
      { say: 'I’ve sorted the table.', changes: [{ ...sort('Shops'), by: ['Revenue'] }] },
    ]);
    expect(said(2)).toContain('“Sales”');
    expect(state).toMatchObject({ phase: 'done', say: 'I’ve sorted the table.' });
    expect(shown(book, 'B2:B4').flat()).toEqual([500, 800, 1200]);
  });

  it('go back when they come to something else than what is said of them', async () => {
    const prices = () =>
      bookWith({
        Prices: [
          ['Item', 'Price', 'Units', 'Revenue'],
          ['Beans', 13.55, 400, '=B2*C2'],
          ['Kettle', 51.45, 32, '=B3*C3'],
          ['Total', null, null, '=SUM(D2:D3)'],
        ],
      });
    const round = (formula: string) => ({ op: 'set', range: 'Prices!Price', formula });
    const say = 'Rounded to 10 cents: 13.55 is 13.6 now, and 51.45 is 51.5.';
    const wrong = { say, changes: [round('=MROUND([Price]*10,10)/10')] };
    const { said, state, book } = await run(
      'Round the prices to 10 cents',
      [wrong, { say, changes: [round('=MROUND([Price],0.1)')] }],
      { book: prices() },
    );
    expect(said(1)).toContain('You say 13.6, 51.5, and no cell shows that after these changes');
    expect(said(1)).toContain('B2: 13.55 → 14, B3: 51.45 → 51');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['claim'] });
    expect(shown(book, 'B2:B3').flat()).toEqual([13.6, 51.5]);
    // Said once more, the person is told.
    const { notes } = await run('Round the prices to 10 cents', [wrong, wrong], {
      book: prices(),
    });
    expect(notes()).toEqual([
      'Please check: 13.6, 51.5 are in none of the cells, files and messages.',
    ]);
    // What can be told from the cells before and after is right: a figure, a sum and a difference.
    const double = { op: 'compute', range: 'Prices!Units', times: 2 };
    const right = await run(
      'Twice the units',
      [
        {
          say: 'Beans have 800 units now instead of 400. The total goes up by 7,066.4 to 14,132.8.',
          changes: [double],
        },
      ],
      { book: prices() },
    );
    expect([right.left, right.notes()]).toEqual([0, []]);
  });

  it('wait for the person when they fill in cells that nobody spoke of', async () => {
    const book = () =>
      bookWith({
        Orders: [
          ['No.', 'Shop', 'Note'],
          ...[
            ['D1', 'Mitte ', 'call back'],
            ['D2', 'Nord', null],
            ['D3', 'West', null],
          ],
        ],
      });
    const filled = { op: 'clean', range: 'Orders', do: ['spaces'], empty: 'above' };
    const answer = { say: 'All tidy.', changes: [filled] };
    const { said, state } = await run('Clean up this sheet', [answer, answer], { book: book() });
    expect(said(1)).toContain(
      'fills 2 empty cells, such as C3 “call back”, and nobody asked for that',
    );
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['filled'] });
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'filled', count: 2 } });
    const right = await run('Fill the gaps in the notes with the one above', [answer], {
      book: book(),
    });
    expect(shown(right.book, 'C2:C4').flat()).toEqual(['call back', 'call back', 'call back']);
  });

  it('are none when the model says that it is about to make them', async () => {
    const { said } = await run('项目做成下拉选择', [
      { say: '正在为“项目”列添加下拉菜单。', changes: [] },
      { say: '没有这一列。', changes: [] },
    ]);
    expect(said(1)).toContain('changes was empty');
  });

  it('are none when the model only says so', async () => {
    const { state, notes, book } = await run('Make the header bold', [
      { say: 'I made the header bold.', changes: [] },
      { say: 'I made the header bold!', changes: [] },
    ]);
    expect(book.log).toEqual([]);
    expect(state.say).toBe('Nothing was changed in the workbook.');
    expect(notes()[0]).toContain('gave no changes');
  });
});

describe('changes that wait for a click in Auto-edit, too', () => {
  it('write over what is there when something is only to be added', async () => {
    const over = { op: 'set', range: 'Shops!A2:A4', formula: '=ROW()-1' };
    const answer = { say: 'Numbered.', changes: [over] };
    const words = '在最前面加一列序号';
    const { state, said, book } = await run(words, [answer, answer]);
    expect(said(1)).toContain('writes over what is there: Shops!A2:A4, such as A2 “Mitte”');
    expect(state.steps[2]).toMatchObject({ kind: 'returned', why: ['column', 'over'] });
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'over', count: 3 } });
    expect(book.log).toEqual([]);
    // To change what is there is another thing, and so is what goes where nothing is.
    for (const [request, change] of [
      ['Rename Mitte and add a chart later', { op: 'set', range: 'A2', value: 'Center' }],
      ['Add a note', { op: 'set', range: 'F1', value: 'Checked' }],
      // What was there is still in it.
      ['在每个店名后面加上“店”', { op: 'set', range: 'A2:A3', values: [['Mitte店'], ['Nord店']] }],
    ] as [string, object][]) {
      const other = await run(request, [{ say: 'Done.', changes: [change] }, answer]);
      expect(other.state.phase).toBe('done');
    }
  });

  it('delete what nobody asked to delete', async () => {
    const answer = {
      say: 'Sorted, without Nord.',
      changes: [{ op: 'delete', table: 'Shops', where: { column: 'Shop', is: 'Nord' } }],
    };
    const { turn, state, said, book } = await run('Sort the shops by revenue', [answer, answer]);
    expect(said(1)).toContain('Nobody asked to delete this: deleted 1 rows: Shops!3:3');
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'gone' } });
    expect(book.log).toEqual([]);
    await turn.apply(turn.chosen, signal());
    expect(shown(book, 'A2:A4')).toEqual([['Mitte'], ['West'], [null]]);
    // Asked for, it is done.
    const other = await run('Remove Nord', [answer]);
    expect(other.state.phase).toBe('done');
  });

  it('delete more than clutter when only tidying was asked for', async () => {
    const book = () =>
      bookWith({
        Orders: [
          ['No.', 'Shop', 'Notes'],
          [1, 'Mitte', 'call back'],
          [1, 'Mitte', 'call back'],
          [null, null, null],
          [2, 'Nord', null],
        ],
      });
    const phase = async (words: string, ...changes: object[]) => {
      const answer = { say: 'Tidy.', changes };
      const { state } = await run(words, [answer, answer, answer], { book: book() });
      return `${state.phase} ${state.asks?.kind ?? ''}`.trim();
    };
    const notes = { op: 'delete', columns: ['Notes'] };
    const twice = { op: 'dedupe', table: 'Orders' };
    const empty = { op: 'delete', rows: 'empty' };
    expect(await phase('Clean up this sheet', notes)).toBe('waiting gone');
    expect(await phase('整理一下，删除重复行和空行', notes, twice, empty)).toBe('waiting gone');
    expect(await phase('Tidy up: remove duplicates and the empty rows', twice, empty)).toBe('done');
    expect(await phase('整理这张表', twice, empty)).toBe('done');
    expect(await phase('Clean up and remove the notes', notes, twice, empty)).toBe('done');
    expect(await phase('去掉备注这一列', notes)).toBe('done');
    // To turn down colors, charts or formulas means no rows.
    expect(await phase('不要条件格式，按门店排序', notes)).toBe('waiting gone');
    expect(await phase('Remove the colors and sort it by shop', notes)).toBe('waiting gone');
    expect(await phase('Remove the colors and the notes', notes)).toBe('done');
    // Rows that come twice may be meant so.
    expect(await phase('Sort it by shop', twice)).toBe('waiting gone');
  });

  it('can’t be taken back', async () => {
    const { turn, state, book } = await run('Delete the notes', [
      { say: 'The sheet is gone.', changes: [{ op: 'delete', sheet: 'Notes' }] },
    ]);
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'final', names: ['Notes'] } });
    await turn.apply(turn.chosen, signal());
    expect(book.info().sheets).toHaveLength(1);
    expect(turn.canUndo).toBe(false);
  });

  it('write values over formulas', async () => {
    const answer = {
      say: 'Updated.',
      changes: [{ op: 'set', range: 'Notes!B1', value: 2500 }],
    };
    const { state, said } = await run('Update the sum', [answer, answer]);
    expect(said(1)).toContain('Values would be written over formulas: 1 in Notes!B1');
    expect(state).toMatchObject({ phase: 'waiting', asks: { kind: 'values', count: 1 } });
    const asked = await run('Turn the sum into a plain value', [answer]);
    expect(asked.state.phase).toBe('done');
  });

  it('fill in numbers from nowhere', async () => {
    const people = { op: 'column', table: 'Shops', name: 'Staff', values: [14, 23, 31] };
    const { state, said } = await run('Add the staff of each shop', [
      { say: 'Added.', changes: [people] },
      { say: 'Added.', changes: [people] },
    ]);
    expect(said(1)).toContain('in no cell, file or message: 14, 23, 31');
    expect(state).toMatchObject({
      phase: 'waiting',
      asks: { kind: 'unknown', figures: ['14', '23', '31'] },
    });
    const told = await run('Add the staff: Mitte 14, Nord 23, West 31', [
      { say: 'Added.', changes: [people] },
    ]);
    expect(told.state.phase).toBe('done');
  });

  it('and not for those that a copy takes from a column that is new as well', async () => {
    const { book, state, said } = await run('Number the shops from 501, and copy them', [
      {
        say: 'Numbered and copied.',
        changes: [
          { op: 'column', table: 'Shops', name: 'Code', formula: '=ROW()+499' },
          { op: 'copy', from: 'Shops', to: 'Again' },
        ],
      },
    ]);
    expect(() => said(1)).toThrow();
    expect(state.phase).toBe('done');
    expect(JSON.stringify(book.info().sheets.map(({ name }) => name))).toContain('Again');
  });
});

describe('a conversation', () => {
  it('goes on with what was changed before', async () => {
    const book = bookWith(shops());
    const chart = { op: 'chart', data: 'Shops', values: ['Revenue'], title: 'Revenue' };
    const first = await run('Show the revenue', [{ say: 'Here it is.', changes: [chart] }], {
      book,
    });
    const { asked, said, state } = await run(
      'As a line chart',
      [{ say: 'A line now.', changes: [{ op: 'chart', name: 'Revenue', type: 'line' }] }],
      { book, before: [first.turn] },
    );
    expect(asked[0].slice(1, 3)).toEqual([
      { role: 'user', content: 'Show the revenue' },
      {
        role: 'assistant',
        content: 'Here it is.\n[Changes made: column chart “Revenue” at Shops!F1 of Shops!B2:B4]',
      },
    ]);
    expect(said(0)).toContain('LAST CHANGED\nthe chart “Revenue” on Shops');
    expect(book.info().sheets[0].charts).toMatchObject([{ type: 'line' }]);
    expect(state.phase).toBe('done');
  });

  it('says so when what is to be undone is from an earlier session', async () => {
    const turns = [
      { words: 'Add the margin', say: 'Added.', done: ['Shops!E1:E4 filled'], before: true },
      { words: 'Thanks', say: 'You’re welcome.', done: [] },
    ];
    const { asked, state } = await run('Undo that', [], { turns });
    expect(asked).toEqual([]);
    expect(state.say).toBe(
      'Those changes are from an earlier session, so they can’t be undone here any more. Say how it should be, and I’ll change it.',
    );
    // What was taken back then is no reason.
    const undone = [{ ...turns[0], undone: true }];
    const other = await run('Undo that', [{ say: 'There is nothing to undo.', changes: [] }], {
      turns: undone,
    });
    expect(other.asked).toHaveLength(1);
  });

  it('takes back what a request changed, in words or by an operation', async () => {
    const book = bookWith(shops());
    const first = await run('Add the margin', [{ say: 'Added.', changes: [margin] }], { book });
    const { state, asked } = await run('Undo that', [], { book, before: [first.turn] });
    expect(asked).toEqual([]);
    expect(state).toMatchObject({ phase: 'done', say: 'The workbook is as it was before that.' });
    expect(shown(book, 'E1')).toEqual([[null]]);

    const summary = {
      ...{ op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'By shop' },
    };
    const second = await run('Sum up by shop', [{ say: 'Done.', changes: [summary] }], { book });
    const third = await run(
      'Only for the shops with visits',
      [
        { say: 'I make it anew.', changes: [{ op: 'undo' }], more: 'the same with visits only' },
        {
          say: 'Only Mitte and West now.',
          changes: [{ ...summary, where: { column: 'Visits', above: 0 } }],
        },
      ],
      { book, before: [second.turn] },
    );
    expect(third.said(1)).toContain('took back what the request before changed');
    expect(shown(book, 'By shop!A2:B4')).toEqual([
      ['Mitte', 1200],
      ['West', 500],
      ['Total', 1700],
    ]);
    expect(third.state.say).toBe('Only Mitte and West now.');
    expect(third.turn.canUndo).toBe(true);
  });

  it('takes back what a question turns down when the model only answers it', async () => {
    const colored = { op: 'highlight', range: 'Shops!B2:B4', when: '< 600', color: '#C00000' };
    const words = 'No colors, I just want to know which shop sells least';
    const answer = { say: 'West, with 500 (Shops!B4).', changes: [] };
    const start = async (...changes: object[]) => {
      const book = bookWith(shops());
      const { turn } = await run('Color what is low', [{ say: 'Red now.', changes }], { book });
      return { book, before: [turn] };
    };
    const own = await start(colored);
    const { state } = await run(words, [answer], own);
    expect(stateOf(own.book)[0].rules).toEqual([]);
    expect(state).toMatchObject({ phase: 'done', say: 'West, with 500 (Shops!B4).' });
    expect(state.rounds.map(({ changes }) => changes[0].kind)).toEqual(['undo']);
    // In Ask first it waits for a click, and the answer is there.
    const asks = await start(colored);
    const waits = await run(words, [answer], { ...asks, automatic: false });
    expect(waits.state).toMatchObject({ phase: 'waiting', say: 'West, with 500 (Shops!B4).' });
    expect(stateOf(asks.book)[0].rules).toHaveLength(1);
    await waits.turn.apply(waits.turn.chosen, signal());
    expect(stateOf(asks.book)[0].rules).toEqual([]);
    expect(waits.turn.state.say).toBe('West, with 500 (Shops!B4).');
    // To leave the format alone is no wish to have the old one back.
    const alone = await start(colored);
    const words2 = 'Don’t change the colors, just tell me which shop sells least';
    expect((await run(words2, [answer], alone)).state.rounds).toEqual([]);
    // Something else that the last request made isn’t what they turn down.
    const more = await start(colored, margin);
    const kept = await run(words, [answer], more);
    expect(kept.state.rounds).toEqual([]);
    expect(stateOf(more.book)[0].rules).toHaveLength(1);
  });

  it('takes back what a question turns down, and answers it', async () => {
    const book = bookWith(shops());
    const colored = { op: 'highlight', range: 'Shops!B2:B4', when: '< 600', color: '#C00000' };
    const marked = await run('Color what is low', [{ say: 'Red now.', changes: [colored] }], {
      book,
    });
    expect(stateOf(book)[0].rules).toHaveLength(1);
    const words = 'No colors, I just want to know which shop sells least';
    const { state, said } = await run(
      words,
      [
        { say: 'I take the colors back.', changes: [{ op: 'undo' }] },
        { say: 'West, with 500 (Shops!B4).', changes: [] },
      ],
      { book, before: [marked.turn] },
    );
    expect(said(0)).toContain('leave changes empty but for {"op":"undo"}');
    expect(said(1)).toContain('STILL TO DO\nthe question');
    expect(stateOf(book)[0].rules).toEqual([]);
    expect(state).toMatchObject({ phase: 'done', say: 'West, with 500 (Shops!B4).' });
    // Nothing else is done for a question without a click.
    const gone = { op: 'delete', table: 'Shops', where: { column: 'Revenue', above: 600 } };
    const kept = await run(
      words,
      [
        { say: 'Only West is left.', changes: [gone] },
        { say: 'Only West is left.', changes: [gone] },
      ],
      { book, before: [marked.turn] },
    );
    expect(kept.state).toMatchObject({ phase: 'waiting', asks: { kind: 'question' } });
    expect(shown(book, 'A2:A4')).toEqual([['Mitte'], ['Nord'], ['West']]);
  });

  it('makes a summary anew in the place of the one before, with its chart', async () => {
    const summary = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Sums' };
    const chart = {
      op: 'chart',
      data: 'Sums',
      labels: 'Shop',
      values: ['Revenue'],
      title: 'Sales',
    };
    const answer = {
      say: 'Only shops with visits.',
      changes: [{ ...summary, where: 'Visits > 0' }],
    };
    const before = async () => {
      const book = bookWith(shops());
      const { turn } = await run('Sum up', [{ say: 'Done.', changes: [summary, chart] }], { book });
      return { book, before: [turn] };
    };
    const visited = [
      ['Mitte', 1200],
      ['West', 500],
      ['Total', 1700],
    ];
    const words = 'Only those with visits';
    const made = await run(words, [answer], await before());
    expect(made.asked).toHaveLength(1);
    expect(shown(made.book, 'Sums!A2:B5')).toEqual([...visited, [null, null]]);
    const [{ charts }] = made.book.sheets.filter(({ name }) => name === 'Sums');
    expect(charts.map(({ title, series }) => [title, series?.[0].values])).toEqual([
      ['Sales', 'Sums!B2:B3'],
    ]);
    expect(made.state).toMatchObject({ phase: 'done', say: 'Only shops with visits.' });
    expect(changeText(made.state.rounds[0].changes[0])).toBe(
      'What the last request made is replaced',
    );
    expect(made.before[0].state.undone).toEqual({ left: 0, stays: [], replaced: true });
    expect(made.state.steps.map(({ kind }) => kind)).toEqual(['read', 'thought', 'undone', 'made']);

    // Undo brings back what was there before the request: the first one, which can go as well.
    await made.turn.undo();
    expect(shown(made.book, 'Sums!A2:B5')).toEqual([
      ...[
        ['Mitte', 1200],
        ['Nord', 800],
        ['West', 500],
      ],
      ['Total', 2500],
    ]);
    expect(made.book.sheets.find(({ name }) => name === 'Sums')!.charts).toHaveLength(1);
    expect(made.turn.state.undone).toEqual({ left: 0, stays: [] });
    const [all] = made.before;
    expect([all.state.undone, all.canUndo]).toEqual([undefined, true]);
    await all.undo();
    expect(made.book.info().sheets.map(({ name }) => name)).toEqual(['Shops', 'Notes']);

    // In Ask first all of it is one proposal, and nothing is done before.
    const asks = await run(words, [answer], { ...(await before()), automatic: false });
    expect(asks.state.proposal?.changes.map(changeText)).toEqual([
      'What the last request made is replaced',
      'New sheet “Sums”: Revenue by Shop, 2 groups',
      'Sums: column chart “Sales”',
    ]);
    expect(shown(asks.book, 'Sums!A5:B5')).toEqual([['Total', 2500]]);
    await asks.turn.apply(asks.turn.chosen, signal());
    expect(shown(asks.book, 'Sums!A2:B5')).toEqual([...visited, [null, null]]);

    // Another chart takes the place of the old one.
    const line = await run(
      'As lines, and only with visits',
      [{ ...answer, changes: [...answer.changes, { ...chart, type: 'line', title: 'Lines' }] }],
      await before(),
    );
    const sums = line.book.sheets.find(({ name }) => name === 'Sums')!;
    expect(sums.charts.map(({ title }) => title)).toEqual(['Lines']);

    // A chart that doesn’t fit what is made instead is missed.
    const byVisits = { ...summary, by: 'Visits' };
    const other = await run(
      'By visits instead',
      [
        { say: 'By visits.', changes: [byVisits] },
        { say: 'By visits.', changes: [byVisits, { ...chart, labels: 'Visits' }] },
      ],
      await before(),
    );
    expect(other.said(1)).toContain(
      'The chart “Sales” of the last request goes with what is taken',
    );
    expect(other.state.steps[2]).toMatchObject({ kind: 'returned', why: ['chart'] });
    const own = other.book.sheets.find(({ name }) => name === 'Sums')!;
    expect(own.charts.map(({ labels }) => labels)).toEqual(['Sums!A2:A4']);

    // Made anew twice, each Undo goes one request back.
    const start = await before();
    const second = await run(words, [answer], start);
    const third = await run(
      'All of them, by revenue',
      [{ say: 'All.', changes: [{ ...summary, show: ['sum Revenue', 'count'] }] }],
      { book: start.book, before: [...start.before, second.turn] },
    );
    expect(shown(start.book, 'Sums!A5:C5')).toEqual([['Total', 2500, 3]]);
    await third.turn.undo();
    expect(shown(start.book, 'Sums!A2:B4')).toEqual(visited);
    expect(shown(start.book, 'Sums!A5:C5')).toEqual([[null, null, null]]);
    await second.turn.undo();
    expect(shown(start.book, 'Sums!A5:B5')).toEqual([['Total', 2500]]);

    // In words it does the same, and what was changed since is told.
    const then = await before();
    const again = await run(words, [answer], then);
    const back = await run('Undo that', [], {
      ...{ book: then.book, before: [...then.before, again.turn] },
    });
    expect(back.state.say).toBe('The workbook is as it was before that.');
    expect(shown(then.book, 'Sums!A5:B5')).toEqual([['Total', 2500]]);
    const late = await before();
    const last = await run(words, [answer], late);
    late.book.type('Shops!B2', 1300);
    await last.turn.undo();
    expect(last.turn.state.undone).toEqual({ left: 0, stays: [], lost: true });
    expect(late.book.info().sheets.map(({ name }) => name)).toEqual(['Shops', 'Notes']);

    // Where the last request did more than that, nothing goes by itself.
    const book = bookWith(shops());
    const first = await run('Sum up', [{ say: 'Done.', changes: [summary, margin] }], { book });
    const kept = await run(words, [answer, { say: 'Which name?', changes: [] }], {
      ...{ book, before: [first.turn] },
    });
    expect(kept.said(1)).toContain('there is a sheet “Sums” already');
    expect(shown(book, 'Sums!A5:B5')).toEqual([['Total', 2500]]);
  });

  it('keeps the chart of a summary whose columns have other names now', async () => {
    const year = (own: number, cost: number): Entry[][] => [
      ['Month', 'Revenue', 'Cost'],
      ...['Jan', 'Feb'].map((m, i) => [m, own + i, cost + i]),
    ];
    const book = bookWith({ '2025': year(10, 5), '2026': year(20, 7) });
    const both = { op: 'summarize', from: ['2025', '2026'], by: 'Month', to: 'Both' };
    const first = await run(
      'Revenue of both years by month with a line chart',
      [
        {
          say: 'There it is.',
          changes: [
            { ...both, show: 'sum Revenue' },
            { op: 'chart', type: 'line', data: 'Both', values: ['2025', '2026'], title: 'Years' },
          ],
        },
      ],
      { book },
    );
    const next = await run(
      'The costs as well',
      [{ say: 'With costs now.', changes: [{ ...both, show: ['sum Revenue', 'sum Cost'] }] }],
      { book, before: [first.turn] },
    );
    expect(next.left).toBe(0);
    const { charts } = book.info().sheets.find(({ name }) => name === 'Both')!;
    expect(charts).toMatchObject([{ title: 'Years', type: 'line' }]);
    expect(book.sheets.find(({ name }) => name === 'Both')!.charts[0].series).toHaveLength(4);
  });

  it('is told what made a summary, when the model changes that by hand', async () => {
    const summary = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Sums' };
    const book = bookWith(shops());
    const first = await run('Sum up', [{ say: 'Done.', changes: [summary] }], { book });
    const byHand = [
      { op: 'delete', rows: [3] },
      { op: 'set', range: 'Sums!B2:B3', values: [[1200], [500]] },
    ];
    const { said, state } = await run(
      'Only with visits',
      [
        { say: 'Done.', changes: byHand },
        { say: 'Only those with visits.', changes: [{ ...summary, where: 'Visits > 0' }] },
      ],
      { book, before: [first.turn] },
    );
    expect(said(1)).toContain(`“Sums” was made by ${JSON.stringify(summary)}`);
    expect(said(1)).toContain('with "where" for only some of the rows');
    // A filter on the summary that finds nothing is the same wish.
    const fresh = bookWith(shops());
    const sums = await run('Sum up', [{ say: 'Done.', changes: [summary] }], { book: fresh });
    const filtered = await run(
      'Only for 300 visits',
      [
        {
          say: 'Done.',
          changes: [{ op: 'view', sheet: 'Sums', where: { column: 'Shop', is: '300' } }],
        },
        { say: 'No.', changes: [] },
      ],
      { book: fresh, before: [sums.turn] },
    );
    expect(filtered.said(1)).toContain('“Sums” was made by');
    expect(state.say).toBe('Only those with visits.');
    expect(shown(book, 'Sums!A2:B4')).toEqual([
      ...[
        ['Mitte', 1200],
        ['West', 500],
      ],
      ['Total', 1700],
    ]);
  });

  it('makes a summary anew with the charts that later requests made of it', async () => {
    const book = bookWith(shops());
    const before: BookTurn[] = [];
    const say = async (words: string, ...changes: object[]) => {
      const { turn, state } = await run(words, [{ say: 'Done.', changes }], { book, before });
      before.push(turn);
      return state;
    };
    const sums = () => {
      const { charts } = book.sheets.find(({ name }) => name === 'Sums') ?? {};
      return [
        shown(book, 'Sums!A2:B5').filter(([shop]) => shop).length,
        charts?.map((c) => c.type),
      ];
    };
    const summary = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Sums' };
    await say('Sum up by shop', summary);
    await say('Add a chart', { op: 'chart', data: 'Sums', values: ['Revenue'], title: 'Sales' });
    await say('As lines', { op: 'chart', name: 'Sales', type: 'line' });
    expect(sums()).toEqual([4, ['line']]);
    // An Undo of its own that is one request short is no hindrance.
    const visited = { ...summary, where: 'Visits > 0' };
    const { rounds, steps } = await say('Only with visits', { op: 'undo' }, visited);
    expect(sums()).toEqual([3, ['line']]);
    expect(rounds.map(({ changes }) => changes.map(({ kind }) => kind))).toEqual([
      ['undo', 'summary', 'chart'],
    ]);
    expect(steps.map(({ kind }) => kind)).toEqual(['read', 'thought', 'undone', 'made']);
    await before[3].undo();
    expect(sums()).toEqual([4, ['line']]);
    await before[2].undo();
    expect(sums()).toEqual([4, ['column']]);
    await before[1].undo();
    expect(sums()).toEqual([4, []]);
    // Another kind of chart in the same answer is one for the new sheet.
    await say('Add a chart', { op: 'chart', data: 'Sums', values: ['Revenue'], title: 'Sales' });
    const bars = { op: 'chart', name: 'Sales', type: 'bar' };
    await say('Only with visits, and as bars', visited, bars);
    expect(sums()).toEqual([3, ['bar']]);
    await before[5].undo();
    await before[4].undo();
    expect(sums()).toEqual([4, []]);
    // A column of its own would be lost: the model has to say what becomes of it.
    await say('The share', { op: 'column', table: 'Sums', name: 'Share', formula: '=B2/B$5' });
    const { asked } = await run(
      'Only with visits',
      [
        { say: 'Done.', changes: [visited] },
        { say: 'And the share?', changes: [] },
      ],
      { book, before },
    );
    expect(asked).toHaveLength(2);
    expect(sums()).toEqual([4, []]);
  });

  it('goes back once for a request that doesn’t say more', async () => {
    const book = bookWith(shops());
    const bold = (range: string) => ({ op: 'format', range, bold: true });
    const first = await run('Bold names', [{ say: 'Done.', changes: [bold('Shops!A1')] }], {
      book,
    });
    const second = await run('Bold costs', [{ say: 'Done.', changes: [bold('Shops!C1')] }], {
      ...{ book, before: [first.turn] },
    });
    const undo = { say: 'Taken back.', changes: [{ op: 'undo' }] };
    const { state, said } = await run(
      'Back to how it looked before',
      [
        { ...undo, more: 'the rest of it' },
        { ...undo, changes: [{ op: 'undo', requests: 1 }], more: 'the rest' },
        { say: 'It is as it was.', changes: [] },
      ],
      { book, before: [first.turn, second.turn] },
    );
    expect(state.steps.filter(({ kind }) => kind === 'undone')).toHaveLength(1);
    expect(said(2)).toContain('there is nothing to take back');
    expect(first.turn.state.undone).toBeUndefined();
    expect(second.turn.state.undone).toBeDefined();
  });

  it('goes back as many requests as it is told, whatever they had taken the place of', async () => {
    const summary = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Sums' };
    const visited = { ...summary, where: 'Visits > 0' };
    const start = async () => {
      const book = bookWith(shops());
      const first = await run('Sum up', [{ say: 'Done.', changes: [summary] }], { book });
      const second = await run('Only with visits', [{ say: 'Done.', changes: [visited] }], {
        ...{ book, before: [first.turn] },
      });
      return { book, before: [first.turn, second.turn] };
    };
    const names = (book: MemoryWorkbook) => book.info().sheets.map(({ name }) => name);
    const own = await start();
    const both = await run('Undo the last two changes', [], own);
    expect(both.state.say).toBe('The workbook is as it was before that.');
    expect(names(own.book)).toEqual(['Shops', 'Notes']);
    // Taken back itself, all of it is there again.
    const more = await start();
    const { turn } = await run(
      'Take back both, and make the header bold',
      [
        {
          say: 'Bold.',
          changes: [
            { op: 'undo', requests: 2 },
            { op: 'format', range: 'Shops!A1:D1', bold: true },
          ],
        },
      ],
      more,
    );
    expect(names(more.book)).toEqual(['Shops', 'Notes']);
    await turn.undo();
    expect(shown(more.book, 'Sums!A2:A5').flat()).toEqual(['Mitte', 'West', 'Total', null]);
    await more.before[1].undo();
    expect(shown(more.book, 'Sums!A2:A5').flat()).toEqual(['Mitte', 'Nord', 'West', 'Total']);
  });

  it('keeps what was there when nothing can take its place', async () => {
    const summary = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Sums' };
    const book = bookWith(shops());
    const first = await run('Sum up', [{ say: 'Done.', changes: [summary] }], { book });
    let adds = 0;
    book.refuse = (step) =>
      step.do === 'addSheet' && ++adds === 1 ? 'Excel 没有接受这个操作。' : undefined;
    await expect(
      run('Only with visits', [{ say: 'Done.', changes: [{ ...summary, where: 'Visits > 0' }] }], {
        ...{ book, before: [first.turn] },
      }),
    ).rejects.toThrow('Excel');
    expect(adds).toBe(2);
    expect(shown(book, 'Sums!A5:B5')).toEqual([['Total', 2500]]);
    expect(first.turn.canUndo).toBe(true);
  });

  it('keeps what was there when it is stopped before something takes its place', async () => {
    const summary = { op: 'summarize', from: 'Shops', by: 'Shop', show: 'sum Revenue', to: 'Sums' };
    const book = bookWith(shops());
    const first = await run('Sum up', [{ say: 'Done.', changes: [summary] }], { book });
    const stop = new AbortController();
    const turn = new BookTurn({
      ...{ words: 'Only with visits', automatic: true, access: book },
      ...{ turns: [first.turn.past()], earlier: [first.turn] },
      context: { materials: [], includeImages: false },
      request: () =>
        Promise.resolve(
          JSON.stringify({ say: 'Done.', changes: [{ ...summary, where: 'Visits > 0' }] }),
        ),
      onChange: () => undefined,
    });
    book.refuse = (step) => {
      if (step.do === 'removeSheet') stop.abort();
      return undefined;
    };
    await expect(turn.run(stop.signal)).rejects.toThrow();
    expect(shown(book, 'Sums!A5:B5')).toEqual([['Total', 2500]]);
    expect([first.turn.canUndo, turn.state.rounds]).toEqual([true, []]);
  });

  it('takes something back and makes something else in one answer', async () => {
    const before = async () => {
      const book = bookWith(shops());
      const { turn } = await run(
        'Number the shops',
        [
          {
            say: 'Done.',
            changes: [{ op: 'column', name: 'No.', at: 'start', formula: '=ROW()-1' }],
          },
        ],
        { book },
      );
      return { book, before: [turn] };
    };
    // Cells are called as they were when the model saw them.
    const bold = { op: 'format', range: 'C1:C4', bold: true };
    const words = 'No numbers, make the revenue bold instead';
    const made = await run(
      words,
      [{ say: 'Bold.', changes: [{ op: 'undo' }, bold] }],
      await before(),
    );
    expect(made.asked).toHaveLength(1);
    expect(shown(made.book, 'A1:B1')).toEqual([['Shop', 'Revenue']]);
    const [{ blocks = [] }] = made.book.carryOut([
      { do: 'looks', sheet: 'Shops', range: 'A1:C4', keys: ['bold'] },
    ]);
    expect(blocks.filter(({ look }) => look.bold).map(({ range }) => range)).toEqual(['B1:B4']);
    expect(made.state.say).toBe('Bold.');
    // What can’t be made then is asked for again, once that is taken back.
    const again = await run(
      words,
      [
        {
          say: 'Bold.',
          changes: [{ op: 'undo' }, { op: 'format', range: 'Sales!B1', bold: true }],
        },
        { say: 'Bold now.', changes: [{ op: 'format', range: 'B1:B4', bold: true }] },
      ],
      await before(),
    );
    expect(again.said(1)).toContain('took back what the request before changed');
    expect(again.said(1)).toContain('STILL TO DO');
    expect(again.state.say).toBe('Bold now.');
  });

  it('says how much there was to do when it ends early', async () => {
    const part = (i: number) => ({
      say: `Part ${i}.`,
      changes: [{ op: 'set', range: `Shops!H${i}`, value: `Part ${i}` }],
      more: 'more parts',
    });
    const { notes, asked } = await run(
      'Go on and on',
      rows(12, (i) => [i + 1]).map(([i]) => part(Number(i))),
    );
    expect(asked).toHaveLength(12);
    expect(notes()[0]).toContain('Say “go on” to continue');
  });

  it('asks nothing of the model when nothing is asked of it', async () => {
    const { asked, state } = await run('Thanks!', []);
    expect(asked).toEqual([]);
    expect(state.say).toContain('welcome');
  });
});

describe('what goes on while the model thinks', () => {
  it('is no reason to write into other rows, or over what was typed', async () => {
    const { book, notes } = await run(
      'Rename Nord to North, and West to Wedding',
      [
        {
          say: 'Renamed.',
          changes: [
            { op: 'set', range: 'Shops!A3', value: 'North' },
            { op: 'set', range: 'Shops!A4', value: 'Wedding' },
          ],
        },
      ],
      {
        meanwhile: (own) =>
          own.carryOut([{ do: 'insert', sheet: 'Shops', range: '2:2', move: 'down' }]),
      },
    );
    expect(shown(book, 'A1:A5').flat()).toEqual(['Shop', null, 'Mitte', 'North', 'Wedding']);
    expect(notes()).toEqual([]);

    const typed = await run(
      'Rename Nord to North, and West to Wedding',
      [
        {
          say: 'Renamed.',
          changes: [{ op: 'set', range: 'Shops!A3:A4', values: ['North', 'Wedding'] }],
        },
      ],
      { meanwhile: (own) => own.type('Shops!A4', 'Westend') },
    );
    expect(shown(typed.book, 'A2:A4').flat()).toEqual(['Mitte', 'North', 'Westend']);
    expect(typed.notes()).toEqual(['1 cell you changed in the meantime stays as you left it.']);
  });

  it('can be another workbook, and then nothing is changed', async () => {
    const book = bookWith(shops());
    const other = Array.from({ length: 4 }, () => ['x', 'y', 'z', 'q']);
    await expect(
      run('Add the margin', [{ say: 'Added.', changes: [margin] }], {
        book,
        meanwhile: (own) =>
          own.carryOut([{ do: 'write', sheet: 'Shops', range: 'A1:D4', cells: other }]),
      }),
    ).rejects.toThrow('changed a lot');
    expect(shown(book, 'E1')).toEqual([[null]]);
  });

  it('doesn’t get in the way of Undo later on', async () => {
    const book = bookWith(shops());
    const { turn } = await run('Add the margin', [{ say: 'Added.', changes: [margin] }], { book });
    book.carryOut([{ do: 'insert', sheet: 'Shops', range: '1:1', move: 'down' }]);
    book.type('Shops!A1', 'My shops');
    await turn.undo();
    expect(turn.state.undone).toEqual({ left: 0, stays: [] });
    expect(written(book, 'A1:E3')).toEqual([
      ['My shops', null, null, null, null],
      ['Shop', 'Revenue', 'Cost', 'Visits', null],
      ['Mitte', 1200, 900, 300, null],
    ]);
  });
});

describe('a request about the selected cells only', () => {
  const selected = (...ranges: string[]) => Object.assign(bookWith(shops()), { selected: ranges });
  it('shows the model nothing else, and changes nothing else', async () => {
    const { said, book, state, notes } = await run(
      'Make the names upper case',
      [
        {
          say: 'All in capitals.',
          changes: [
            { op: 'clean', range: 'A2:A3', do: ['upper'] },
            { op: 'set', range: 'A4', value: 'WEST' },
          ],
        },
        { say: 'All in capitals.', changes: [{ op: 'clean', range: 'A2:A3', do: ['upper'] }] },
      ],
      { book: selected('A1:B3'), onlySelected: true },
    );
    expect(said(0)).toContain('Shops!A1:B3. Only these cells may be seen and changed');
    expect(said(0)).toContain('2 | Mitte | 1200');
    expect(said(0)).not.toMatch(/West|900|Notes/);
    expect(said(1)).toContain('Only the selected cells may change (Shops!A1:B3)');
    expect(shown(book, 'A2:A4').flat()).toEqual(['MITTE', 'NORD', 'West']);
    expect(state.steps[0]).toMatchObject({ selected: 'A1:B3', only: true, cells: 6 });
    expect(notes()).toEqual([]);
  });
  it('needs something in them', async () => {
    await expect(
      run('Make it bold', [], { book: selected('G1:G9'), onlySelected: true }),
    ).rejects.toThrow('selected cells are empty');
  });
});

describe('when something goes wrong', () => {
  it('makes the other changes when Excel refuses one, where they belong by then', async () => {
    const book = bookWith(shops());
    book.refuse = (step) => (step.do === 'addRule' ? 'Excel can’t do that here.' : undefined);
    const { state, notes } = await run(
      'Do it all',
      [
        {
          say: 'Done.',
          changes: [
            { op: 'highlight', range: 'B2:B4', when: '> 1000' },
            { op: 'insert', rows: '2:2' },
            { op: 'set', range: 'D4', value: 9 },
          ],
        },
      ],
      { book },
    );
    expect(state.rounds[0].changes.map(({ kind }) => kind)).toEqual(['set', 'insert']);
    expect(shown(book, 'D5')).toEqual([[9]]);
    expect(notes()).toEqual([
      'Not done: Shops!B3:B5: cells above 1000 get a color. Excel can’t do that here.',
    ]);
  });

  it('says why in the language of the pane', async () => {
    const book = bookWith(shops());
    book.refuse = (step) => (step.do === 'addRule' ? 'Excel 没有接受这项改动。' : undefined);
    const { notes } = await run(
      'Color it, and add the margin',
      [{ say: 'Done.', changes: [margin, { op: 'highlight', range: 'B2:B4', when: '> 1000' }] }],
      { book },
    );
    expect(notes()).toEqual([
      'Not done: Shops!B2:B4: cells above 1000 get a color. Excel didn’t accept this change.',
    ]);
  });

  it('can still take back what was done before another workbook came to the front', async () => {
    const book = bookWith(shops());
    const before = stateOf(book);
    const { overview } = book;
    const answers = [JSON.stringify({ say: 'Added.', changes: [margin] })];
    const turn = new BookTurn({
      ...{ words: 'Add the margin', automatic: true, turns: [], access: book },
      context: { materials: [], includeImages: false },
      request: async () => answers.shift()!,
      onChange: ({ progress }) => {
        // In the middle of the changes the person looks at something else.
        if (progress?.done) book.overview = async () => ({ ...(await overview()), id: 'other' });
      },
    });
    await expect(turn.run(signal())).rejects.toThrow('Another workbook is in front');
    expect(turn.state.rounds).toMatchObject([{ changes: [{ kind: 'column' }] }]);
    expect(turn.past().done).toHaveLength(1);
    await expect(turn.undo()).rejects.toThrow('Another workbook is in front');
    expect(turn.canUndo).toBe(true);
    book.overview = overview;
    await turn.undo();
    expect(turn.state.undone).toEqual({ left: 0, stays: [] });
    expect(stateOf(book)).toEqual(before);
  });

  it('keeps for Undo what a change did that stopped halfway', async () => {
    const book = bookWith(shops());
    const before = stateOf(book);
    const carry = book.run;
    let calls = 0;
    book.run = async (steps, id) => {
      const at = steps.findIndex((step) => step.do === 'write');
      if (at < 0 && calls !== 1) return carry(steps, id);
      if (++calls === 2) throw new Error('有单元格正在编辑，请先按回车或 Esc，再试一次。');
      const { replies } = await carry(steps.slice(0, at + 1), id);
      return { replies, failed: '有单元格正在编辑，请先按回车或 Esc，再试一次。' };
    };
    const { turn, state, notes } = await run(
      'Rename Mitte',
      [{ say: 'Renamed.', changes: [{ op: 'set', range: 'A2', value: 'Center' }] }],
      { book },
    );
    expect(state.rounds).toMatchObject([{ changes: [{ kind: 'set' }] }]);
    expect(notes()).toEqual([
      'Done only in part: Shops!A2: 1 cell written. A cell is being edited. Press Enter or Esc first, then try again.',
    ]);
    book.run = carry;
    await turn.undo();
    expect(stateOf(book)).toEqual(before);
  });

  it('stops when it is told to, with what is done', async () => {
    const stop = new AbortController();
    const book = bookWith(shops());
    const turn = new BookTurn({
      ...{ words: 'x', automatic: true, turns: [], access: book },
      context: { materials: [], includeImages: false },
      request: async () => {
        stop.abort();
        return JSON.stringify({ say: '', changes: [margin] });
      },
      onChange: () => undefined,
    });
    await expect(turn.run(stop.signal)).rejects.toThrow('Stopped');
    expect(book.log).toEqual([]);
    expect(turn.past().stopped).toBe(true);
  });

  it('has the model write again what was cut off or can’t be read', async () => {
    const { asked, state } = await run('Add the margin', [
      new ModelError('Too long', 'response', undefined, false, '{"think":"'),
      '{"say":',
      { say: 'Added.', changes: [margin] },
    ]);
    expect(String(asked[1].slice(-1)[0].content)).toContain('cut off');
    expect(String(asked[2].slice(-1)[0].content)).toContain('not the JSON');
    expect(state).toMatchObject({ phase: 'done', say: 'Added.' });
  });
});
