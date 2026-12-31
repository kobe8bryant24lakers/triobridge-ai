import { describe, expect, it } from 'vitest';
import { memoryWorkbook, type MemoryWorkbook } from '../src/workbook/memory';
import type { Step } from '../src/workbook/types';

const sales = () =>
  memoryWorkbook([
    {
      name: 'Sales',
      cells: [
        ['Region', 'Units', 'Price', 'Total'],
        ['North', 10, 4, '=B2*C2'],
        ['South', 5, 4, '=B3*C3'],
        ['East', 8, 5, '=B4*C4'],
        ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
      ],
    },
    {
      name: 'Summary',
      cells: [
        ['South', '=Sales!D3'],
        ['All', '=Sales!D5'],
      ],
    },
  ]);
async function run(book: MemoryWorkbook, ...steps: Step[]) {
  const { id } = await book.overview();
  const { replies, failed } = await book.run(steps, id);
  if (failed) throw new Error(failed);
  return replies;
}
const values = async (book: MemoryWorkbook, sheet: string, range: string) =>
  (await run(book, { do: 'cells', sheet, range }))[0].values;

describe('a workbook in memory', () => {
  it('says what is in it, and works formulas out', async () => {
    const book = sales();
    expect(await book.overview()).toMatchObject({
      active: 'Sales',
      selected: ['A1'],
      sheets: [
        { name: 'Sales', used: 'A1:D5' },
        { name: 'Summary', used: 'A1:B2' },
      ],
    });
    const [read] = await run(book, { do: 'cells', sheet: 'Sales', range: 'A4:D5' });
    expect(read.values).toEqual([
      ['East', 8, 5, 40],
      ['Total', 23, null, 100],
    ]);
    expect(read.formulas).toEqual([
      [0, 3, '=B4*C4'],
      [1, 1, '=SUM(B2:B4)'],
      [1, 3, '=SUM(D2:D4)'],
    ]);
    expect(await values(book, 'Summary', 'B1:B2')).toEqual([[20], [100]]);
  });

  it('takes what is written as Excel does, texts that look like numbers too', async () => {
    const book = sales();
    await run(book, {
      ...{ do: 'write', sheet: 'Sales', range: 'F1:F7' },
      cells: [['00123'], ["'00123"], ['1,200'], ['2026-03-05'], ['12%'], [null], ['=1+1']],
    });
    expect(await values(book, 'Sales', 'F1:F7')).toEqual([
      ...[[123], ['00123'], [1200], [46086], [0.12], [null], [2]],
    ]);
    const [{ formats }] = await run(book, { do: 'cells', sheet: 'Sales', range: 'F4:F5' });
    expect(formats).toEqual([
      { range: 'F4', code: 'yyyy-mm-dd' },
      { range: 'F5', code: '0%' },
    ]);
    // A cell for texts keeps them as they are, but for the sign that says that it is one.
    await run(
      book,
      { do: 'style', sheet: 'Sales', range: 'G1:G3', look: { number: '@' } },
      { do: 'write', sheet: 'Sales', range: 'G1:G3', cells: [["'012"], ['012'], ['=1+1']] },
    );
    expect(await values(book, 'Sales', 'G1:G3')).toEqual([['012'], ['012'], ['=1+1']]);
    // Nothing leaves a cell as it is, and an empty text empties it.
    await run(book, { do: 'write', sheet: 'Sales', range: 'F1:F2', cells: [[null], ['']] });
    expect(await values(book, 'Sales', 'F1:F2')).toEqual([[123], [null]]);
  });

  it('moves references when rows come and go, and loses those to what is deleted', async () => {
    const book = sales();
    await run(book, { do: 'insert', sheet: 'Sales', range: '3:4', move: 'down' });
    expect(await values(book, 'Sales', 'A1:D7')).toMatchObject({
      2: [null, null, null, null],
      4: ['South', 5, 4, 20],
      6: ['Total', 23, null, 100],
    });
    expect(
      (await run(book, { do: 'cells', sheet: 'Summary', range: 'B1:B2' }))[0].formulas,
    ).toEqual([
      [0, 0, '=Sales!D5'],
      [1, 0, '=Sales!D7'],
    ]);
    await run(book, { do: 'delete', sheet: 'Sales', range: '3:5', move: 'up' });
    expect((await run(book, { do: 'cells', sheet: 'Summary', range: 'B1:B2' }))[0]).toMatchObject({
      values: [['#REF!'], [80]],
      formulas: [
        [0, 0, '=Sales!#REF!'],
        [1, 0, '=Sales!D4'],
      ],
    });
    expect((await run(book, { do: 'cells', sheet: 'Sales', range: 'D4' }))[0].formulas).toEqual([
      [0, 0, '=SUM(D2:D3)'],
    ]);
  });

  it('puts a table’s total row in below it, as Excel does, and takes it out again', async () => {
    const cells = [
      ['Name', 'Units', 'beside 1'],
      ['a', 1, 'beside 2'],
      ['b', 2, 'beside 3'],
      [null, null, 'beside 4'],
      ['below', '=SUM(B2:B3)', 'beside 5'],
    ];
    const book = memoryWorkbook([{ name: 'S', cells }]);
    const total = { do: 'totals', sheet: 'S', name: 'T', range: 'A4:B4' } as const;
    await run(
      book,
      { do: 'addTable', sheet: 'S', range: 'A1:B3', name: 'T' },
      { ...total, on: true },
    );
    // Only what is below the table moves, however much room there is.
    expect(await values(book, 'S', 'A3:C6')).toEqual([
      ['b', 2, 'beside 3'],
      ['Total', 3, 'beside 4'],
      [null, null, 'beside 5'],
      ['below', 3, null],
    ]);
    const tables = async () => (await book.overview()).sheets[0].tables;
    expect(await tables()).toEqual([{ name: 'T', range: 'A1:B4', totals: true }]);
    await run(book, { ...total, on: false });
    expect(await values(book, 'S', 'A3:C6')).toEqual([
      ['b', 2, 'beside 3'],
      [null, null, 'beside 4'],
      ['below', 3, 'beside 5'],
      [null, null, null],
    ]);
    expect(await tables()).toEqual([{ name: 'T', range: 'A1:B3' }]);
  });

  it('names the columns of a table that have no name, as Excel does', async () => {
    const book = memoryWorkbook([{ name: 'S', cells: [['A', null, 'C', null, 'Column1']] }]);
    await run(book, { do: 'addTable', sheet: 'S', range: 'A1:E3', name: 'T' });
    expect(await values(book, 'S', 'A1:E1')).toEqual([['A', 'Column2', 'C', 'Column3', 'Column1']]);
    // The names it gave go again with the columns, and no others.
    await run(
      book,
      { do: 'resizeTable', sheet: 'S', name: 'T', range: 'A1:G3' },
      { do: 'write', sheet: 'S', range: 'F1', cells: [['Column9']] },
      { do: 'resizeTable', sheet: 'S', name: 'T', range: 'A1:C3' },
    );
    expect(await values(book, 'S', 'A1:G1')).toEqual([
      ['A', 'Column2', 'C', null, 'Column1', 'Column9', null],
    ]);
  });

  it('stretches formulas over the rows of a table that grows, and back, as Excel does', async () => {
    const cells = [
      ['Name', 'Units'],
      ['a', 1],
      ['b', 2],
    ];
    const book = memoryWorkbook([{ name: 'S', cells }]);
    const formulas = (last: number) => [
      [`=SUM(B2:B${last})`],
      [`=SUM(B1:B${last})`],
      [`=SUM($B$2:$B$${last})`],
      [`=SUM(A2:B${last})`],
      ...[['=B3'], ['=SUM(B2:B2)'], ['=SUM(B3:B3)'], ['=SUM(B2:B4)'], ['=SUM(B:B)']],
      [`=COUNTA(A1:B${last})`],
    ];
    await run(
      book,
      { do: 'write', sheet: 'S', range: 'D1:D10', cells: formulas(3) },
      { do: 'addTable', sheet: 'S', range: 'A1:B3', name: 'T' },
      { do: 'resizeTable', sheet: 'S', name: 'T', range: 'A1:B5' },
    );
    const told = async () =>
      (await run(book, { do: 'cells', sheet: 'S', range: 'D1:D10' }))[0].formulas?.map(
        ([, , formula]) => [formula],
      );
    expect(await told()).toEqual(formulas(5));
    await run(book, { do: 'resizeTable', sheet: 'S', name: 'T', range: 'A1:C3' });
    expect(await told()).toEqual(formulas(3));
  });

  it('sorts rows with their formulas and looks', async () => {
    const book = sales();
    await run(
      book,
      { do: 'style', sheet: 'Sales', range: 'A2:D2', look: { bold: true } },
      { do: 'sort', sheet: 'Sales', range: 'A2:D4', by: [{ column: 1, down: false }] },
    );
    expect(await values(book, 'Sales', 'A2:D4')).toEqual([
      ['South', 5, 4, 20],
      ['East', 8, 5, 40],
      ['North', 10, 4, 40],
    ]);
    const [{ blocks }] = await run(book, {
      do: 'looks',
      sheet: 'Sales',
      range: 'A2:D4',
      keys: ['bold'],
    });
    expect(blocks).toEqual([
      { range: 'A2:D3', look: { bold: false } },
      { range: 'A4:D4', look: { bold: true } },
    ]);
  });

  it('keeps sheets, tables, charts and rules, and says what it can’t do', async () => {
    const book = sales();
    const [, table, chart, rule] = await run(
      book,
      { do: 'addSheet', name: 'New', after: 'Sales' },
      { do: 'addTable', sheet: 'Sales', range: 'A1:D4', name: 'Orders' },
      {
        do: 'addChart',
        sheet: 'New',
        chart: {
          type: 'column',
          title: 'Units',
          series: [{ values: 'Sales!B2:B4' }],
          at: 'A1',
          width: 480,
          height: 288,
        },
      },
      {
        do: 'addRule',
        sheet: 'Sales',
        range: 'B2:B4',
        rule: { when: { is: 'below', value: 6 }, color: '#C00000' },
      },
    );
    expect([table.name, typeof chart.name, typeof rule.name]).toEqual([
      'Orders',
      'string',
      'string',
    ]);
    expect((await book.overview()).sheets).toMatchObject([
      { name: 'Sales', tables: [{ name: 'Orders', range: 'A1:D4' }] },
      { name: 'New', charts: [{ title: 'Units' }] },
      { name: 'Summary' },
    ]);
    const { id } = await book.overview();
    expect(
      await book.run(
        [
          { do: 'select', sheet: 'New', range: 'B2' },
          { do: 'removeSheet', name: 'Gone' },
          { do: 'removeSheet', name: 'New' },
        ],
        id,
      ),
    ).toEqual({
      replies: [{}],
      failed: expect.stringContaining('Gone'),
    });
    expect((await book.overview()).active).toBe('New');
    expect((await book.run([], 'another')).failed).toBeDefined();
  });

  it('offers choices cell by cell, as Excel does', async () => {
    const book = sales();
    const options = (range: string, list: string[] | null): Step => ({
      ...{ do: 'options', sheet: 'Sales', range, list },
    });
    expect(
      await run(
        book,
        options('B1:D9', ['x']),
        options('C3:C4', ['y']),
        options('C3', null),
        options('B8:C9', null),
        options('A1:B1', null),
      ),
    ).toEqual([{ list: null }, { list: ['x'] }, { list: ['y'] }, { list: ['x'] }, { list: null }]);
    expect(book.sheets[0].options.map(({ range, list }) => `${range} ${list}`).sort()).toEqual([
      ...['B2:D2 x', 'B3:B4 x', 'B5:D7 x', 'C1:D1 x', 'C4 y', 'D3:D4 x', 'D8:D9 x'],
    ]);
  });
});
