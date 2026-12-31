import { describe, expect, it } from 'vitest';
import { applyChanges, takeBack } from '../src/agent/book/apply';
import { readBook } from '../src/agent/book/read';
import type { MemoryWorkbook } from '../src/workbook/memory';
import type { Entry, Step } from '../src/workbook/types';
import { asked, bookWith, shown, stateOf, written, type SheetsGiven } from './helpers/book';

const shop = (): SheetsGiven => ({
  Orders: {
    cells: [
      ['Date', 'Region', 'Amount', 'State', 'Twice'],
      [46030, 'North', 100, 'Paid', '=C2*2'],
      ['2026/1/20', 'south ', 50, 'Open', '=C3*2'],
      [46060, 'North', '25.5', 'Paid', '=C4*2'],
      [46060, 'North', '25.5', 'Paid', '=C5*2'],
      [null, null, null, null, null],
      [46100, 'East', 5, 'Late', '=C7*2'],
      ['Total', null, '=SUM(C2:C7)', null, '=SUM(E2:E7)'],
    ],
    formats: { 'A2:A7': 'yyyy-mm-dd', 'C2:C8': '$#,##0.00', D3: '@' },
  },
  Notes: [
    ['Sum', '=Orders!C8'],
    ['Third', '=Orders!C4'],
    ['0123', '=SUM(Orders!C3:C4)'],
  ],
});
async function apply(book: MemoryWorkbook, operations: unknown[]) {
  const read = await readBook(book, { words: '' });
  const { changes, refused } = await asked(book, operations);
  expect(refused).toEqual([]);
  return applyChanges(book, changes, read);
}

describe('what was done to a workbook', () => {
  const each: [string, ...unknown[]][] = [
    [
      'values and formulas',
      {
        op: 'set',
        range: 'C2:E3',
        values: [
          [1, 'x', '00123'],
          ['=D9', null, ''],
        ],
      },
    ],
    ['a format with its values', { op: 'set', range: 'D2:D4', values: ['2026-03-05', 0.5, true] }],
    ['a new column', { op: 'column', name: 'Half', formula: '=C2/2' }],
    ['a column between others', { op: 'column', name: 'Half', after: 'Region', formula: '=C2/2' }],
    ['more rows', { op: 'append', table: 'Orders', rows: [['2026-04-01', 'West', 9, 'Open']] }],
    [
      'rows between others',
      {
        op: 'insert',
        rows: '3:4',
        values: [
          [1, 'a'],
          [2, 'b'],
        ],
      },
    ],
    ['another row of figures', { op: 'total', table: 'Orders', show: 'max Twice' }],
    ['empty rows', { op: 'insert', rows: '5:5' }],
    ['deleted rows', { op: 'delete', rows: [2, 4] }],
    ['deleted columns', { op: 'delete', columns: ['Amount'] }],
    ['repeated rows', { op: 'dedupe', table: 'Orders' }],
    ['tidied cells', { op: 'clean', range: 'Orders' }],
    ['another word', { op: 'replace', find: 'Paid', with: '00012' }],
    ['other amounts', { op: 'compute', range: 'C2:C7', times: 2 }],
    ['an order of rows', { op: 'sort', table: 'Orders', by: 'Amount descending' }],
    [
      'looks',
      { op: 'format', range: 'A1:E1', bold: true, fill: 'blue', color: 'white', align: 'center' },
      { op: 'format', range: 'A1:E8', border: 'all', width: 'auto', number: 'number' },
      { op: 'format', range: 'A8:E8', border: { which: 'top', style: 'medium' } },
      { op: 'format', range: 'A2:E2', like: 'A1:E1' },
    ],
    [
      'rules, dropdowns and views',
      { op: 'highlight', range: 'C2:C7', when: '< 0' },
      { op: 'options', range: 'D2:D7', list: ['Paid', 'Open'] },
      { op: 'view', freeze: true, filter: true },
    ],
    ['a native table', { op: 'table', range: 'Orders' }],
    ['a summary', { op: 'summarize', by: 'Region', show: 'sum Amount', to: 'Regions' }],
    ['a chart', { op: 'chart', data: 'Orders', values: ['Twice'] }],
    ['a sheet', { op: 'sheet', name: 'Plan', headers: ['a', 'b'], rows: [[1, 2]], total: true }],
    ['a name', { op: 'rename', sheet: 'Orders', name: 'Sales 2026' }],
    [
      'all of that together',
      { op: 'clean', range: 'Orders' },
      { op: 'dedupe', table: 'Orders' },
      { op: 'delete', rows: 'empty' },
      { op: 'column', name: 'Half', after: 'Amount', formula: '=C2/2' },
      { op: 'sort', table: 'Orders', by: 'Region' },
      { op: 'table', range: 'Orders' },
      { op: 'summarize', by: 'Region', show: 'sum Half', to: 'Regions' },
      { op: 'chart', data: 'Regions' },
      { op: 'rename', sheet: 'Orders', name: 'Sales' },
    ],
  ];
  it.each(each)('is taken back: %s', async (_name, ...operations) => {
    const book = bookWith(shop());
    const before = stateOf(book);
    const applied = await apply(book, operations);
    expect(applied.done).toHaveLength(operations.length);
    expect(stateOf(book)).not.toEqual(before);
    const { undo } = applied;
    expect(await takeBack(book, 'book', undo)).toEqual({ left: 0, stays: [] });
    expect(undo).toEqual([]);
    expect(stateOf(book)).toEqual(before);
    expect(shown(book, 'Notes!A1:B3')).toEqual([
      ['Sum', 155],
      ['Third', '25.5'],
      ['0123', 50],
    ]);
  });

  it('stays where the person has written since', async () => {
    const book = bookWith(shop());
    const { undo } = await apply(book, [
      { op: 'set', range: 'C2:C3', values: [1, 2] },
      { op: 'set', range: 'D2', value: 'Gone' },
    ]);
    book.type('Orders!C3', 3);
    expect(await takeBack(book, 'book', undo)).toEqual({ left: 1, stays: [] });
    expect(shown(book, 'Orders!C2:D3')).toEqual([
      [100, 'Paid'],
      [3, 'Open'],
    ]);
  });

  it('goes back to its row after a sort, with what was changed in it', async () => {
    const book = bookWith(shop());
    const { undo } = await apply(book, [
      { op: 'sort', table: 'Orders', by: [{ column: 'State', descending: false }] },
    ]);
    expect(shown(book, 'Orders!D2:D7').flat()).toEqual([
      'Late',
      'Open',
      'Paid',
      'Paid',
      'Paid',
      null,
    ]);
    book.type('Orders!D2', 'Settled');
    book.type('Orders!E3', '=C3*3');
    await takeBack(book, 'book', undo);
    expect(written(book, 'Orders!D2:E7')).toEqual([
      ['Paid', '=C2*2'],
      ['Open', '=C3*3'],
      ['Paid', '=C4*2'],
      ['Paid', '=C5*2'],
      [null, null],
      ['Settled', '=C7*2'],
    ]);
  });

  it('keeps lines and sheets that something was written into, and takes back the rest', async () => {
    const book = bookWith(shop());
    const { undo } = await apply(book, [
      { op: 'set', range: 'D2:D5', values: ['a', 'b', 'c', 'd'] },
      { op: 'insert', rows: '4:4' },
      { op: 'sheet', name: 'Plan', headers: ['a'], rows: [[1]] },
      { op: 'chart', data: 'Plan' },
    ]);
    book.type('Orders!B4', 'mine');
    book.type('Plan!C9', 'mine, too');
    expect(await takeBack(book, 'book', undo)).toEqual({
      left: 0,
      stays: ['Plan', 'Orders!A4:E4'],
    });
    expect(shown(book, 'Orders!B2:D6')).toEqual([
      ['North', 100, 'Paid'],
      ['south ', 50, 'Open'],
      ['mine', null, null],
      ['North', '25.5', 'Paid'],
      ['North', '25.5', 'Paid'],
    ]);
    expect(book.info().sheets.map(({ name, charts }) => [name, charts.length])).toEqual([
      ['Orders', 0],
      ['Plan', 0],
      ['Notes', 0],
    ]);
  });

  it('takes back in one go what needs no look at the workbook', async () => {
    const book = bookWith(shop());
    const before = stateOf(book);
    const { undo } = await apply(book, [
      { op: 'rename', sheet: 'Orders', to: 'Sold' },
      { op: 'view', sheet: 'Sold', freeze: true },
      { op: 'highlight', range: 'Sold!B2:B4', when: '> 1', bold: true },
    ]);
    const { run } = book;
    const runs: number[] = [];
    let refuse = true;
    book.run = async (steps, id) => {
      runs.push(steps.length);
      // One that is refused leaves those before it done, and it goes on from there.
      if (!refuse) return run(steps, id);
      refuse = false;
      return { ...(await run(steps.slice(0, 1), id)), failed: 'Excel is busy.' };
    };
    await expect(takeBack(book, 'book', undo)).rejects.toThrow('Excel is busy.');
    expect(await takeBack(book, 'book', undo)).toEqual({ left: 0, stays: [] });
    expect(runs).toEqual([3, 2]);
    expect(stateOf(book)).toEqual(before);
  });

  it('leaves no heading behind that Excel gave a new column of a native table', async () => {
    const book = bookWith({
      S: [[null, 'Name', 'Units'], [null, 'a', 1], [null, 'b', 2], [], [null, '=SUM(C2:C3)']],
    });
    await apply(book, [{ op: 'table', range: 'S!B1:C3', name: 'Units' }]);
    const before = stateOf(book);
    for (const operation of [
      { op: 'column', table: 'Units', name: 'Twice', formula: '=[Units]*2' },
      { op: 'column', table: 'Units', name: 'No.', before: 'Name', values: [1, 2] },
      { op: 'append', table: 'Units', rows: [['c', 3]] },
    ]) {
      const { undo } = await apply(book, [operation]);
      expect(stateOf(book)).not.toEqual(before);
      expect(await takeBack(book, 'book', undo)).toEqual({ left: 0, stays: [] });
      expect(stateOf(book)).toEqual(before);
    }
  });

  it('takes the total row of a native table away, with the room that was made for it', async () => {
    const book = bookWith({ S: [['Name', 'Units'], ['a', 1], ['b', 2], [], ['Note']] });
    await apply(book, [{ op: 'table', range: 'S!A1:B3', name: 'Units' }]);
    const before = stateOf(book);
    const { done, undo } = await apply(book, [{ op: 'total', table: 'Units' }]);
    expect(done.map(({ kind }) => kind)).toEqual(['total']);
    expect(written(book, 'A3:B6')).toEqual([
      ...[
        ['b', 2],
        ['Total', '=SUBTOTAL(109,B2:B3)'],
        [null, null],
        ['Note', null],
      ],
    ]);
    expect(await takeBack(book, 'book', undo)).toEqual({ left: 0, stays: [] });
    expect(stateOf(book)).toEqual(before);
    expect(book.info().sheets[0].tables).toEqual([{ name: 'Units', range: 'A1:B3' }]);
  });

  it('gives cells their looks back when a table goes', async () => {
    const book = bookWith(shop());
    book.carryOut([
      { do: 'style', sheet: 'Orders', range: 'A1:E1', look: { bold: true, fill: '#E9EEF8' } },
    ]);
    const before = stateOf(book);
    // Excel leaves the colors of a table that goes in its cells.
    const { run } = book;
    book.run = async (steps, id) => {
      const done = await run(steps, id);
      if (steps.some((step) => step.do === 'removeTable'))
        await run(
          [{ do: 'style', sheet: 'Orders', range: 'A1:E7', look: { fill: '#2447A8', bold: true } }],
          id,
        );
      return done;
    };
    const applied = await apply(book, [{ op: 'table', range: 'Orders', name: 'All' }]);
    expect(applied.done).toHaveLength(1);
    // The table goes first, and then what it left.
    for (const step of applied.undo.flatMap((one) => (one.kind === 'steps' ? one.steps : [])))
      await book.run([step], 'book');
    expect(stateOf(book)).toEqual(before);
  });

  it('stops at what Excel refuses, without a half of it', async () => {
    const book = bookWith(shop());
    const before = stateOf(book);
    book.refuse = (step) =>
      step.do === 'write' && step.sheet === 'Orders' && step.range.startsWith('D')
        ? 'Excel can’t do that.'
        : undefined;
    const applied = await apply(book, [
      { op: 'column', name: 'Half', after: 'Amount', formula: '=C2/2' },
      { op: 'chart', data: 'Orders', values: ['Twice'] },
    ]);
    expect(applied).toMatchObject({
      ...{ done: [], undo: [], shifts: [] },
      refused: { change: { kind: 'column' }, why: 'Excel can’t do that.' },
      left: [{ kind: 'chart' }],
    });
    expect(stateOf(book)).toEqual(before);
    book.refuse = (step) =>
      step.do === 'delete' && step.range === '2:2' ? 'Excel can’t do that.' : undefined;
    const other = await apply(book, [
      { op: 'set', range: 'B2', value: 'West' },
      { op: 'delete', rows: [2, 4, 5] },
    ]);
    expect(other).toMatchObject({ done: [{ kind: 'set' }], left: [] });
    expect(shown(book, 'Orders!B2:B5')).toEqual([['West'], ['south '], ['North'], ['North']]);
    await takeBack(book, 'book', other.undo);
    expect(stateOf(book)).toEqual(before);
  });

  it('goes back when Excel stops in the middle of a step', async () => {
    const book = bookWith(shop());
    const before = stateOf(book);
    // Some rows are written, and some cells look different, by the time it says no.
    const halfway: Step[] = [
      { do: 'write', sheet: 'Orders', range: 'C2:C3', cells: [[200], [100]] },
      { do: 'style', sheet: 'Orders', range: 'A1', look: { bold: true } },
    ];
    const { run } = book;
    book.run = async (steps, id) => {
      const at = steps.findIndex(({ do: kind }) => kind === 'write' || kind === 'style');
      if (at < 0) return run(steps, id);
      const { replies } = await run(steps.slice(0, at), id);
      await run(
        halfway.filter((step) => step.do === steps[at].do),
        id,
      );
      book.run = run;
      return { replies, failed: 'Excel can’t do that.' };
    };
    const breaking = book.run;
    for (const operation of [
      { op: 'compute', range: 'Orders!C2:C6', times: 2 },
      { op: 'format', range: 'Orders!A1:C1', bold: true },
    ]) {
      book.run = breaking;
      const applied = await apply(book, [operation]);
      expect(applied).toMatchObject({
        ...{ done: [], undo: [], refused: { why: 'Excel can’t do that.' } },
      });
      expect(applied.refused!.halfway).toBeUndefined();
      expect(stateOf(book)).toEqual(before);
    }
  });

  it('is kept for Undo when Excel can’t be reached any more', async () => {
    const book = bookWith(shop());
    const before = stateOf(book);
    const read = await readBook(book, { words: '' });
    const set = (range: string) => ({ op: 'set', range, value: 'x' });
    const { changes } = await asked(book, ['Orders!B2', 'Notes!A9', 'Orders!B3'].map(set));
    const gone = async () => {
      throw new Error('Excel isn’t there.');
    };
    const { run } = book;
    book.run = async (steps, id) => {
      const at = steps.findIndex((step) => step.do === 'write' && step.sheet === 'Notes');
      const { replies } = await run(steps.slice(0, at + 1), id);
      book.run = gone;
      return { replies, failed: 'A cell is being edited.' };
    };
    const applied = await applyChanges(book, changes, read);
    expect(applied).toMatchObject({
      done: [{ at: { sheet: 'Orders' } }],
      refused: {
        change: { at: { sheet: 'Notes' } },
        why: 'A cell is being edited.',
        halfway: true,
      },
      left: [{ at: { sheet: 'Orders' } }],
    });
    expect(shown(book, 'Notes!A9')).toEqual([['x']]);
    book.run = run;
    await takeBack(book, 'book', applied.undo);
    expect(stateOf(book)).toEqual(before);
    // One that never gets through hasn’t done anything.
    book.run = gone;
    const none = await applyChanges(book, changes, read);
    expect(none).toMatchObject({ done: [], undo: [], refused: { why: 'Excel isn’t there.' } });
    expect(none.refused!.halfway).toBeUndefined();
  });

  it('can’t be taken back when a sheet was deleted, and says so', async () => {
    const book = bookWith(shop());
    const applied = await apply(book, [{ op: 'delete', sheet: 'Notes' }]);
    expect(applied).toMatchObject({ final: true, undo: [] });
    expect(book.info().sheets).toHaveLength(1);
  });

  it('is made in parts when there is much of it, and stops between them', async () => {
    const rows: Entry[][] = Array.from({ length: 9000 }, (_, i) => [i, i % 7, 'x']);
    const book = bookWith({ Long: [['a', 'b', 'c'], ...rows] });
    const calls: number[] = [];
    const { run } = book;
    book.run = (steps, id) => {
      calls.push(steps.length);
      return run(steps, id);
    };
    const read = await readBook(book, { words: '' });
    const { changes } = await asked(book, [
      { op: 'compute', range: 'A2:A9001', plus: 1 },
      { op: 'compute', range: 'B2:B9001', plus: 1 },
      { op: 'replace', find: 'x', with: 'y' },
    ]);
    calls.length = 0;
    const stop = new AbortController();
    const seen: number[] = [];
    const applied = await applyChanges(book, changes, read, {
      signal: stop.signal,
      progress: (done) => {
        seen.push(done);
        if (done === 1) stop.abort();
      },
    });
    expect(calls).toHaveLength(2);
    expect(applied).toMatchObject({ stopped: true, left: [{ kind: 'replace' }] });
    expect(applied.done).toHaveLength(2);
  });
});
