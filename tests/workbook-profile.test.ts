import { describe, expect, it } from 'vitest';
import { Grid } from '../src/workbook/grid';
import { memoryWorkbook, type MemorySheet } from '../src/workbook/memory';
import { blocksOn } from '../src/workbook/profile';
import { parseArea } from '../src/workbook/refs';

/** The blocks of a sheet, read as a request reads it. */
async function blocks(cells: MemorySheet['cells'], formats?: MemorySheet['formats']) {
  const book = memoryWorkbook([{ name: 'S', cells, formats }]);
  const { id, sheets } = await book.overview();
  const range = sheets[0].used ?? 'A1';
  const { replies } = await book.run([{ do: 'cells', sheet: 'S', range }], id);
  const read = replies[0] as ConstructorParameters<typeof Grid>[1];
  return blocksOn(new Grid(parseArea(range, 'S')!, read), sheets[0]);
}
const rows = (area: { top: number; bottom: number }) => [area.top, area.bottom];

describe('what stands on a sheet', () => {
  it('tells title, header, body and total row apart', async () => {
    const [table, ...others] = await blocks([
      ['Sales 2026'],
      [],
      ['Region', 'Units', 'Price', 'Total'],
      ['North', 10, 4, '=B4*C4'],
      ['South', 5, 4, '=B5*C5'],
      ['East', 8, 5, '=B6*C6'],
      ['Total', '=SUM(B4:B6)', null, '=SUM(D4:D6)'],
    ]);
    expect(others).toEqual([]);
    expect(table).toMatchObject({ title: 'Sales 2026', header: 3, total: 7 });
    expect(rows(table.body)).toEqual([4, 6]);
    expect(table.columns.map(({ name, kind }) => [name, kind])).toEqual([
      ...[
        ['Region', 'text'],
        ['Units', 'number'],
        ['Price', 'number'],
        ['Total', 'number'],
      ],
    ]);
    expect(table.columns[1]).toMatchObject({ min: 5, max: 10, sum: 23 });
    expect(table.columns[3].formula).toMatchObject({ text: '=B4*C4', count: 3 });
  });

  it('knows several rows of figures below a table, and sums within a row from those', async () => {
    const [table] = await blocks([
      ['Region', 'Q1', 'Q2', 'Both', 'Note'],
      ['North', 10, 4, '=SUM(B2:C2)', 'new'],
      ['South', 5, 4, '=SUM(B3:C3)', 'old'],
      ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)', '=SUM(D2:D3)', null],
      ['Average', '=AVERAGE(B2:B3)', '=AVERAGE(C2:C3)', null, null],
      ['Highest', '=MAX(B2:B3)', null, null, null],
    ]);
    expect(table).toMatchObject({ header: 1, total: 4, area: { bottom: 6 } });
    expect(rows(table.body)).toEqual([2, 3]);
    const [without] = await blocks([
      ['Region', 'Q1', 'Q2', 'Both', 'Note'],
      ['North', 10, 4, '=SUM(B2:C2)', 'new'],
      ['South', 5, 4, '=SUM(B3:C3)', 'old'],
    ]);
    expect(without.total).toBeUndefined();
    expect(rows(without.body)).toEqual([2, 3]);
  });

  it('finds several blocks, beside and below each other', async () => {
    const found = await blocks([
      ['Name', 'Age', null, 'City', 'People'],
      ['Ann', 31, null, 'Berlin', 3],
      ['Bob', 44, null, 'Rome', 2],
      [],
      [],
      ['Rate', 0.19],
    ]);
    expect(found.map(({ area, header }) => [area.top, area.left, area.right, header])).toEqual([
      ...[
        [1, 1, 2, 1],
        [1, 4, 5, 1],
        [6, 1, 2, undefined],
      ],
    ]);
  });

  it('takes a name that is a value of its own column as well', async () => {
    for (const marks of [
      ['Late', '', 'late', 'late'],
      ['加急', '加急', '', '加急'],
    ]) {
      const [table] = await blocks(
        [
          ['Order', 'Shop'],
          ['D1', 'North'],
          ['D2', 'South'],
          ['D3', 'North'],
        ].map((row, i) => [...row, i ? i * 10 : 'Units', marks[i]]),
      );
      expect(table).toMatchObject({ header: 1 });
    }
    // The first line of a list without names comes again below.
    for (const list of [
      [
        ['North', 'Open'],
        ['South', 'Paid'],
        ['North', 'Open'],
      ],
      [
        ['North', 'n/a'],
        ['South', 5],
        ['North', 7],
      ],
    ])
      expect((await blocks(list))[0].header).toBeUndefined();
  });

  it('takes years and months for headers, and a list of names with one', async () => {
    const [years] = await blocks([
      [null, 2024, 2025, 2026],
      ['Rent', 100, 110, 120],
      ['Power', 30, 31, 35],
    ]);
    expect(years).toMatchObject({ header: 1 });
    expect(years.columns.map(({ name }) => name)).toEqual(['', '2024', '2025', '2026']);
    const [names] = await blocks([
      ['Customer', 'Contact'],
      ['Acme', 'Ann'],
      ['Beta', 'Bob'],
    ]);
    expect(names.header).toBe(1);
    // Nothing tells the first row from the others.
    const [plain] = await blocks([
      [1, 2],
      [3, 4],
      [5, 6],
    ]);
    expect(plain.header).toBeUndefined();
  });

  it('keeps a table together over an empty row, and says where that is', async () => {
    const [table, ...others] = await blocks([
      ['Order', 'Amount'],
      ['A-1', 10],
      [],
      ['A-2', 12],
      ['A-3', 9],
    ]);
    expect(others).toEqual([]);
    expect(rows(table.body)).toEqual([2, 5]);
    expect(table.emptyRows).toEqual([3]);
  });
});

describe('what looks wrong in a column', () => {
  it('finds numbers and dates that are texts, stray spaces and spellings', async () => {
    const [{ columns, duplicates }] = await blocks(
      [
        ['Date', 'Region', 'Revenue', 'Phone'],
        [46023, 'North', 1200, '010-5555'],
        ['2026/3/5', 'north ', '1,300', '010-5556'],
        [46030, 'South', 900, '010-5557'],
        [46031, 'NORTH', 800, '010-5558'],
        [46030, 'South', 900, '010-5557'],
        ['3/4/2026', 'East', '12 00', '010-5559'],
      ],
      { 'A2:A7': 'yyyy-mm-dd' },
    );
    const [date, region, revenue, phone] = columns;
    expect(date).toMatchObject({ kind: 'date', datesAsText: [3, 7] });
    expect(region.spaces).toEqual([3]);
    expect(region.variants).toEqual([{ to: 'North', from: ['NORTH', 'north '] }]);
    expect(region.values).toEqual([
      ...[
        ['South', 2],
        ['North', 1],
        ['north ', 1],
        ['NORTH', 1],
        ['East', 1],
      ],
    ]);
    expect(revenue).toMatchObject({ kind: 'number', numbersAsText: [3], sum: 3800 });
    expect(phone).toMatchObject({ kind: 'text', numbersAsText: [], datesAsText: [] });
    expect(duplicates).toEqual([6]);
  });

  it('finds errors, a number among formulas, and one that is different', async () => {
    const [{ columns }] = await blocks([
      ['Units', 'Price', 'Total'],
      [2, 3, '=A2*B2'],
      [3, 3, 9],
      [4, 0, '=A4/B4'],
      [5, 3, '=A5*B5'],
      [6, 3, '=A6*B6'],
    ]);
    expect(columns[2]).toMatchObject({ errors: [4], constants: [3], odd: [4] });
    expect(columns[2].formula).toMatchObject({ text: '=A2*B2', count: 3 });
  });

  it('finds several formats of numbers and dates in one column', async () => {
    const [{ columns }] = await blocks(
      [
        ['Day', 'Share'],
        [46023, 0.1],
        [46024, 0.2],
        [46025, 0.3],
      ],
      { 'A2:A3': 'yyyy-mm-dd', A4: 'm/d/yy', 'B2:B4': '0%' },
    );
    expect(columns[0].formats).toEqual([
      ['yyyy-mm-dd', 2],
      ['m/d/yy', 1],
    ]);
    expect(columns[1].formats).toEqual([['0%', 3]]);
  });
});
