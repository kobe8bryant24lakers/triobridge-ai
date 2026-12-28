import { describe, expect, it } from 'vitest';
import { Grid } from '../src/workbook/grid';
import { draftOf, memoryWorkbook, type MemoryWorkbook } from '../src/workbook/memory';
import { parseArea } from '../src/workbook/refs';
import type { BookInfo, Cell, CellsRead, Entry, Step } from '../src/workbook/types';

/** A sheet as Excel would have told it: with values that formulas gave there. */
function grid(sheet: string, cells: (Cell | { is: Cell; formula: string })[][]): Grid {
  const width = Math.max(...cells.map((row) => row.length));
  const read: CellsRead = {
    values: cells.map((row) =>
      Array.from({ length: width }, (_, c) => {
        const one = row[c] ?? null;
        return typeof one === 'object' && one ? one.is : one;
      }),
    ),
    formulas: cells.flatMap((row, r) =>
      row.flatMap((one, c): [number, number, string][] =>
        typeof one === 'object' && one ? [[r, c, one.formula]] : [],
      ),
    ),
    formats: [],
  };
  return new Grid({ sheet, top: 1, left: 1, bottom: cells.length, right: width }, read);
}
function draft(sheets: Record<string, Parameters<typeof grid>[1]>, more: Partial<BookInfo> = {}) {
  const grids = new Map(Object.entries(sheets).map(([name, cells]) => [name, grid(name, cells)]));
  const info: BookInfo = {
    ...{ id: 'x', name: 'x.xlsx', active: Object.keys(sheets)[0], selected: ['A1'] },
    sheets: [...grids].map(([name, { area }]) => ({
      name,
      used: `A1:${String.fromCharCode(64 + area.right)}${area.bottom}`,
      ...{ tables: [], charts: [] },
    })),
    ...more,
  };
  return draftOf(info, grids);
}
const read = (book: MemoryWorkbook, sheet: string, range: string) =>
  book.carryOut([{ do: 'cells', sheet, range }])[0] as CellsRead;
const write = (sheet: string, range: string, cells: Entry[][]): Step => ({
  ...{ do: 'write', sheet, range, cells },
});

describe('a workbook that changes are tried out in', () => {
  const shop = () =>
    draft({
      Sales: [
        ['Item', 'Price', 'Units', 'Total', 'Rank'],
        ['A', 2, 10, { is: 20, formula: '=B2*C2' }, { is: 1, formula: '=RANKED(D2)' }],
        ['B', 3, 10, { is: 30, formula: '=B3*C3' }, { is: 2, formula: '=RANKED(D3)' }],
        ['All', null, null, { is: 50, formula: '=SUM(D2:D3)' }, null],
      ],
      Notes: [
        ['Best', { is: 'B', formula: '=FILTERED(Sales!A2:A3)' }],
        ['Sum', { is: 50, formula: '=sales!D4' }],
      ],
    });

  it('keeps what Excel said until the cells behind it change', () => {
    const book = shop();
    expect(read(book, 'Sales', 'D2:E4').values).toEqual([
      ...[
        [20, 1],
        [30, 2],
        [50, null],
      ],
    ]);
    book.carryOut([write('Sales', 'B2', [[4]])]);
    // What it can work out it does, and of the rest it says so.
    const { values, unknown } = read(book, 'Sales', 'D2:E4');
    expect(values).toEqual([
      ...[
        [40, null],
        [30, 2],
        [70, null],
      ],
    ]);
    expect(unknown).toEqual([[0, 1]]);
    expect(read(book, 'Notes', 'B1:B2')).toMatchObject({ values: [['B'], [70]] });
    expect(read(book, 'Notes', 'B1:B2').unknown).toBeUndefined();
    book.carryOut([write('Sales', 'A3', [['C']])]);
    expect(read(book, 'Notes', 'B1:B2')).toMatchObject({
      values: [[null], [70]],
      unknown: [[0, 0]],
    });
  });

  it('follows rows that come and go, and what is lost with them', () => {
    const book = shop();
    book.carryOut([{ do: 'insert', sheet: 'Sales', range: '3:3', move: 'down' }]);
    expect(read(book, 'Notes', 'B1:B2')).toMatchObject({
      values: [[null], [50]],
      formulas: [
        [0, 0, '=FILTERED(Sales!A2:A4)'],
        [1, 0, '=sales!D5'],
      ],
    });
    book.carryOut([
      write('Sales', 'B3:D3', [[5, 1, '=B3*C3']]),
      { do: 'delete', sheet: 'Sales', range: '2:2', move: 'up' },
    ]);
    expect(read(book, 'Sales', 'A2:D4').values).toEqual([
      [null, 5, 1, 5],
      ['B', 3, 10, 30],
      ['All', null, null, 35],
    ]);
    expect(read(book, 'Notes', 'B2').values).toEqual([[35]]);
    expect(book.info().sheets[0].used).toBe('A1:E4');
  });

  it('knows errors that a change would make', () => {
    const book = shop();
    book.carryOut([
      write('Sales', 'F2:F3', [['=D2/C2'], ['=D3/B4']]),
      { do: 'delete', sheet: 'Sales', range: '4:4', move: 'up' },
    ]);
    expect(read(book, 'Sales', 'F2:F3').values).toEqual([[2], ['#REF!']]);
    expect(read(book, 'Notes', 'B2').values).toEqual([['#REF!']]);
  });

  it('renames and removes sheets in formulas, too', () => {
    const book = shop();
    book.carryOut([{ do: 'renameSheet', name: 'Sales', to: 'Sales 2026' }]);
    expect(read(book, 'Notes', 'B2')).toMatchObject({
      values: [[50]],
      formulas: [[0, 0, "='Sales 2026'!D4"]],
    });
    book.carryOut([{ do: 'removeSheet', name: 'Sales 2026' }]);
    expect(read(book, 'Notes', 'B2')).toMatchObject({
      values: [['#REF!']],
      formulas: [[0, 0, '=#REF!']],
    });
  });

  it('says of rows that weren’t read only that they aren’t known', () => {
    const own = grid('Long', [['Units'], [1], [2]]);
    const book = draftOf(
      {
        ...{ id: 'x', name: 'x.xlsx', active: 'Long', selected: [] },
        sheets: [
          { name: 'Long', used: 'A1:A9000', tables: [], charts: [] },
          { name: 'Other', used: 'A1:B5', tables: [], charts: [] },
        ],
      },
      new Map([['Long', own]]),
    );
    book.carryOut([write('Long', 'C1:C3', [['=SUM(A2:A3)'], ['=SUM(A2:A9000)'], ['=Other!A1']])]);
    expect(read(book, 'Long', 'C1:C3')).toMatchObject({
      values: [[3], [null], [null]],
      unknown: [
        [1, 0],
        [2, 0],
      ],
    });
  });

  it('takes a thousand rows out of a long table at once', () => {
    const rows = Array.from({ length: 6000 }, (_, i): (Cell | { is: Cell; formula: string })[] => [
      `N${i}`,
      i,
      { is: i * 2, formula: `=B${i + 2}*2` },
      { is: 0, formula: `=B${i + 2}/SUM($B$2:$B$6001)` },
    ]);
    const book = draft({ Data: [['Name', 'Units', 'Twice', 'Share'], ...rows] });
    const started = Date.now();
    const gone = Array.from({ length: 1000 }, (_, i) => 5001 - i * 5);
    book.carryOut(
      gone.map((row): Step => ({
        ...{ do: 'delete', sheet: 'Data', range: `${row}:${row}`, move: 'up' },
      })),
    );
    expect(read(book, 'Data', 'A5:C5001')).toMatchObject({
      values: { 0: ['N3', 3, 6], 1: ['N5', 5, 10] },
      formulas: { 0: [0, 2, '=B5*2'], 1: [1, 2, '=B6*2'] },
    });
    expect(book.info().sheets[0].used).toBe('A1:D5001');
    expect(Date.now() - started).toBeLessThan(6000);
  });

  it('gives the same as the workbook whose steps it tries out', async () => {
    const start: Entry[][] = [
      ['Region', 'Units', 'Price', 'Total'],
      ['North', 10, 4, '=B2*C2'],
      ['South', 5, 4, '=B3*C3'],
      ['East', 8, 5, '=B4*C4'],
      ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
    ];
    const book = memoryWorkbook([{ name: 'S', cells: start }]);
    const used = parseArea('A1:D5', 'S')!;
    const [before] = book.carryOut([{ do: 'cells', sheet: 'S', range: 'A1:D5' }]);
    const other = draftOf(book.info(), new Map([['S', new Grid(used, before as CellsRead)]]));
    const steps: Step[] = [
      write('S', 'B3', [[50]]),
      { do: 'insert', sheet: 'S', range: '4:4', move: 'down' },
      write('S', 'A4:D4', [['West', 1, 1, '=B4*C4']]),
      { do: 'sort', sheet: 'S', range: 'A2:D5', by: [{ column: 3, down: true }] },
      { do: 'delete', sheet: 'S', range: 'C:C', move: 'left' },
    ];
    const last: Step[] = [{ do: 'cells', sheet: 'S', range: 'A1:C6' }];
    book.carryOut(steps);
    other.carryOut(steps);
    expect(other.carryOut(last)).toEqual(book.carryOut(last));
  });
});
