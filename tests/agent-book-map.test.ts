import { describe, expect, it } from 'vitest';
import { bookListing, cellsNamed, rangeListing } from '../src/agent/book/map';
import { completeSheets, readBook } from '../src/agent/book/read';
import { memoryWorkbook, type MemorySheet } from '../src/workbook/memory';
import { parseArea } from '../src/workbook/refs';

const orders: MemorySheet = {
  name: 'Orders',
  cells: [
    ['Date', 'Region', 'Units', 'Price', 'Total'],
    [46023, 'North', 10, 4, '=C2*D2'],
    ['2026/1/6', 'north ', 5, 4, '=C3*D3'],
    [46030, 'South', 8, 0, '=C4/D4'],
    [46030, 'South', 8, 0, '=C5/D5'],
    ['Total', null, '=SUM(C2:C5)', null, '=SUM(E2:E5)'],
  ],
  formats: { 'A2:A5': 'yyyy-mm-dd', 'E2:E6': '#,##0.00' },
};
const prices: MemorySheet = {
  name: 'Price list',
  cells: [
    ['Code', 'Price'],
    [1001, 4],
    [1002, 5],
  ],
};
const read = (sheets: MemorySheet[], words = '') => readBook(memoryWorkbook(sheets), { words });

describe('the workbook as the model sees it', () => {
  it('shows small tables whole, with what looks wrong', async () => {
    const text = bookListing(await read([orders, prices]));
    expect(text).toMatchInlineSnapshot(`
      "2 sheets. The active one is Orders.

      Sheet Orders
      Table A1:E6, header in row 1, rows 2 to 5, total in row 6
      A Date: dates; TEXT, NO DATE: A3 "2026/1/6"
      B Region: text; SPELLINGS: "north " for "North"; STRAY SPACES: B3
      E Total: numbers; ANOTHER FORMULA: E4 =C4/D4, E5 =C5/D5; ERRORS: E4 #DIV/0!, E5 #DIV/0!
      REPEATED ROWS: 5
      Row | A | B | C | D | E
      1 | Date | Region | Units | Price | Total
      2 | 2026-01-01 | North | 10 | 4 | 40 {=C2*D2}
      3 | "2026/1/6" | "north " | 5 | 4 | 20
      4 | 2026-01-08 | South | 8 | 0 | #DIV/0! {=C4/D4}
      5 | 2026-01-08 | South | 8 | 0 | #DIV/0! {=C5/D5}
      6 | Total |  | 31 {=SUM(C2:C5)} |  | #DIV/0! {=SUM(E2:E5)}

      Sheet 'Price list'
      Table A1:B3, header in row 1, rows 2 to 3
      Row | A | B
      1 | Code | Price
      2 | 1001 | 4
      3 | 1002 | 5"
    `);
  });

  it('tells of a large table what all its rows say, and shows the first and the last', async () => {
    const rows = Array.from({ length: 900 }, (_, i) => [
      ...[`Order ${i + 1}`, ['North', 'South', 'East'][i % 3], i + 1, `=C${i + 2}*2`],
    ]);
    const text = bookListing(
      await read([{ name: 'Big', cells: [['Order', 'Region', 'Units', 'Twice'], ...rows] }]),
    );
    expect(text).toContain('Table A1:D901, header in row 1, rows 2 to 901');
    expect(text).toContain('A Order: text, 900 different');
    expect(text).toContain('B Region: text, 3 different: North 300, South 300, East 300');
    expect(text).toContain('C Units: numbers 1 to 900, sum 405450');
    expect(text).toContain('D Twice: =C2*2 filled down, 2 to 1800, sum 810900');
    expect(text).toContain('2 | Order 1 | North | 1 | 2 {=C2*2}');
    expect(text).toContain('… rows 7 to 899 aren’t shown');
    // That nothing is wrong has to be said: a model finds something otherwise.
    expect(text).toContain('Checked in all rows: no stray spaces, other spellings,');
    expect(text).toContain('901 | Order 900 | East | 900 | 1800');
    expect(text.length).toBeLessThan(1300);
  });

  it('keeps to the room there is, the selected sheet first', async () => {
    const wide = (name: string): MemorySheet => ({
      name,
      cells: [
        ['Name', 'Remark'],
        ...Array.from({ length: 200 }, (_, i) => [`${name} ${i}`, `Something about ${i}`]),
      ],
    });
    const book = memoryWorkbook(['One', 'Two', 'Three'].map(wide));
    book.active = 'Two';
    const text = bookListing(await readBook(book, { words: '' }), { most: 9000 });
    expect(text.length).toBeLessThan(9000);
    expect(text).toContain('150 | Two 148');
    expect(text).not.toContain('| One 148');
    expect(text).toContain('Sheet One');
  });

  it('shows cells that are asked for, in full', async () => {
    const book = await read([orders]);
    expect(rangeListing(book, parseArea('Orders!C2:E3', '')!)).toBe(
      'Orders!C2:E3\n2 | 10 | 4 | 40 {=C2*D2}\n3 | 5 | 4 | 20 {=C3*D3}',
    );
  });
});

describe('cells that a request names', () => {
  it('come with what they refer to, and why a lookup finds nothing', async () => {
    const book = await read([
      {
        name: 'Orders',
        cells: [
          ['Code', 'Price'],
          ['1002', "=VLOOKUP(A2,'Price list'!A:B,2,FALSE)"],
        ],
      },
      prices,
    ]);
    const told = cellsNamed('Why am I getting an error in cell B2?', book);
    expect(told).toContain("Orders!B2 =VLOOKUP(A2,'Price list'!A:B,2,FALSE) gives #N/A");
    expect(told).toContain('A2 is "1002" (a text)');
    expect(told).toContain("'Price list'!A3 has 1002 as a number");
    expect(cellsNamed('Compare Q1 and Q2', book)).toBe('');
  });
});

describe('a sheet that is too large', () => {
  it('is read in part first, and whole when a change is about it', async () => {
    const rows = Array.from({ length: 3000 }, (_, i) => [i + 1, `=A${i + 1}*2`]);
    const book = memoryWorkbook([{ name: 'Big', cells: rows }]);
    const first = await readBook(book, { words: '', most: 2000 });
    expect(first.partly.get('Big')).toBe(3000);
    expect(bookListing(first)).toContain('only rows 1 to 1000 of 3000 were read');
    const whole = await completeSheets(book, first, ['Big']);
    expect(whole.partly.size).toBe(0);
    expect(whole.grids.get('Big')!.value(3000, 2)).toBe(6000);
  });
});
