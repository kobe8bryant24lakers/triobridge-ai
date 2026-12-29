import { describe, expect, it } from 'vitest';
import { unfounded, unheardNumbers } from '../src/agent/book/figures';
import { lookUp, onlySeen, sheetsNeeded } from '../src/agent/book/look';
import { bookListing } from '../src/agent/book/map';
import { readBook } from '../src/agent/book/read';
import { parseArea } from '../src/workbook/refs';
import { asked, bookWith } from './helpers/book';

const book = () =>
  bookWith({
    Orders: {
      cells: [
        ['Date', 'Region', 'Amount'],
        [46030, 'North', 1234567],
        [46040, 'South', 50],
        [46060, 'North', 25.5],
        [46100, 'East', 5],
      ],
      formats: { 'A2:A5': 'yyyy-mm-dd' },
    },
    'Price list': [['Rate'], [0.19]],
  });
const read = () => readBook(book(), { words: '' });

describe('what the model asks to see', () => {
  it('is cells, or figures worked out from all rows', async () => {
    const text = lookUp(await read(), [
      'Orders!B2:C3',
      { from: 'Orders', by: 'Region', show: ['sum Amount', 'count'] },
      { from: 'Orders', show: 'average Amount', where: { column: 'Amount', below: 1000 } },
      { from: 'Orders', by: 'Date by month', show: 'count' },
      'Costs!A1',
    ]);
    expect(text.split('\n\n')).toEqual([
      'Orders!B2:C3\n2 | North | 1234567\n3 | South | 50',
      '{"from":"Orders","by":"Region","show":["sum Amount","count"]}, from Orders!A1:C5, 4 of 4 rows, the largest sum Amount first\nRegion | sum Amount | count\nNorth | 1234592.5 | 2\nSouth | 50 | 1\nEast | 5 | 1\nAll together | 1234647.5 | 4',
      '{"from":"Orders","show":"average Amount","where":{"column":"Amount","below":1000}}, from Orders!A1:C5, 3 of 4 rows\naverage Amount\n26.8333333333',
      '{"from":"Orders","by":"Date by month","show":"count"}, from Orders!A1:C5, 4 of 4 rows\nDate by month | count\n2026-01 | 2\n2026-02 | 1\n2026-03 | 1\nAll together | 4',
      'Costs!A1: there is no sheet “Costs”. The sheets are “Orders”, “Price list”',
    ]);
  });

  it('is rows of a table, the largest first, or those that meet something', async () => {
    const own = await read();
    const look = (one: object) => lookUp(own, [one]).split('\n').slice(1);
    expect(look({ from: 'Orders', sort: '-Amount', first: 2 })).toEqual([
      'Row | Date | Region | Amount',
      '2 | 2026-01-08 | North | 1234567',
      '3 | 2026-01-18 | South | 50',
      '… and 2 more',
    ]);
    expect(
      look({
        ...{ from: 'Orders', where: { column: 'Region', not: 'South' } },
        sort: { column: 'Amount' },
      }),
    ).toEqual([
      ...['Row | Date | Region | Amount', '5 | 2026-03-19 | East | 5'],
      ...['4 | 2026-02-07 | North | 25.5', '2 | 2026-01-08 | North | 1234567'],
    ]);
    expect(look({ from: 'Orders', sort: 'Date descending', first: 1 })[1]).toContain('East');
    expect(look({ from: 'Orders', where: { column: 'Amount', above: 1e9 } })).toEqual([
      'no such rows',
    ]);
    expect(lookUp(own, [{ from: 'Orders' }])).toContain('5 | 2026-03-19 | East | 5');
    // Groups as well, unless they are in an order of their own.
    expect(look({ from: 'Orders', by: 'Region', show: 'max Amount', first: 1 })).toEqual([
      ...['Region | max Amount', 'North | 1234567', '… and 2 more', 'All together | 1234567'],
    ]);
    expect(look({ from: 'Orders', by: 'Region', show: 'sum Amount', sort: 'Region' })).toEqual([
      ...['Region | sum Amount', 'East | 5', 'North | 1234592.5', 'South | 50'],
      'All together | 1234647.5',
    ]);
    // Of one group there is nothing to put together, and two names stand beside each other.
    expect(look({ from: 'Orders', by: 'Region', where: 'Region = East' })).toHaveLength(2);
    expect(look({ from: 'Orders', by: ['Region', 'Date by month'], show: 'count' })[5]).toBe(
      'All together |  | 4',
    );
  });

  it('puts spellings together that only differ in what nobody sees', async () => {
    const own = await readBook(
      bookWith({
        S: [
          ['Region', 'Month', 'Amount'],
          ['North', 10, 100],
          ['north ', 2, 50],
          ['South', 2, 70],
          ['Ｎorth', 1, 5],
        ],
      }),
      { words: '' },
    );
    const look = (one: object) => lookUp(own, [one]).split('\n').slice(1);
    expect(look({ from: 'S', by: 'Region', show: ['sum Amount', 'count'] })).toEqual([
      ...['Region | sum Amount | count', 'North | 155 | 3', 'South | 70 | 1'],
      'All together | 225 | 4',
      'North also stands for “north ” and “Ｎorth”, which are in its figures',
    ]);
    // The name is the plain one, even where most cells have a space too many.
    const spaced = await readBook(
      bookWith({
        S: [
          ['Region', 'Amount'],
          ['North ', 100],
          ['North ', 50],
          ['North', 70],
          ['South ', 5],
        ],
      }),
      { words: '' },
    );
    expect(lookUp(spaced, [{ from: 'S', by: 'Region', show: 'sum Amount' }]).split('\n')).toEqual([
      '{"from":"S","by":"Region","show":"sum Amount"}, from S!A1:B5, 4 of 4 rows, the largest sum Amount first',
      ...['Region | sum Amount', 'North | 220', 'South | 5', 'All together | 225'],
      'North also stands for “North ”, which is in its figures',
    ]);
    // Numbers that name the groups come in their order.
    expect(look({ from: 'S', by: 'Month', show: 'sum Amount' })).toEqual([
      ...['Month | sum Amount', '1 | 5', '2 | 120', '10 | 100', 'All together | 225'],
    ]);
  });

  it('counts dates and numbers that are texts, and says so', async () => {
    const own = await readBook(
      bookWith({
        Sales: {
          cells: [
            ['Date', 'State', 'Amount'],
            [46023, 'Open', 100],
            ['2026/1/5', 'Open', 20],
            [46060, 'Paid', 70],
            ['2026/2/3', 'Open', '1,200'],
            [46061, 'Open', 9],
            [46062, 'Open', 8],
          ],
          formats: { 'A2:A7': 'yyyy-mm-dd' },
        },
      }),
      { words: '' },
    );
    const look = (one: object) => lookUp(own, [one]).split('\n').slice(1);
    const told =
      'Counted as what they say: 2 texts that are dates, such as A3 “2026/1/5”; 1 text that is a number, such as C5 “1,200”';
    expect(look({ from: 'Sales', by: 'Date by month', show: 'sum Amount' })).toEqual([
      ...['Date by month | sum Amount', '2026-01 | 120', '2026-02 | 1287', 'All together | 1407'],
      told,
    ]);
    const open = {
      from: 'Sales',
      show: ['sum Amount', 'count'],
      where: { column: 'State', is: 'Open' },
    };
    expect(look(open)).toEqual(['sum Amount | count', '1337 | 5', told]);
    const late = {
      from: 'Sales',
      where: { column: 'Date', from: '2026-02-01' },
      columns: ['Date'],
    };
    expect(look(late)).toContain('5 | 2026-02-03');
    // Without any there is nothing to say.
    const paid = await read();
    expect(lookUp(paid, [{ from: 'Orders', show: 'sum Amount' }])).not.toContain('Counted as');
  });

  it('may be about several tables at once', async () => {
    const own = await readBook(
      bookWith({
        A: [
          ['Month', 'Sum'],
          ['Jan', 1],
        ],
        B: [
          ['Month', 'Sum'],
          ['Jan', 2],
        ],
      }),
      { words: '' },
    );
    expect(lookUp(own, [{ from: ['A', 'B'], by: 'Month', show: 'sum Sum' }]).split('\n\n')).toEqual(
      [
        '{"from":"A","by":"Month","show":"sum Sum"}, from A!A1:B2, 1 of 1 rows\nMonth | sum Sum\nJan | 1',
        '{"from":"B","by":"Month","show":"sum Sum"}, from B!A1:B2, 1 of 1 rows\nMonth | sum Sum\nJan | 2',
      ],
    );
  });

  it('may call the only dates of a table “Date”, whatever their column is called', async () => {
    const cells = [
      ['单号', '日期', '金额'],
      ['A1', 46030, 5],
      ['A2', 46060, 7],
    ];
    const formats = { 'B2:B3': 'yyyy-mm-dd' };
    const look = async (one: object, more: { cells: typeof cells; formats: object }) =>
      lookUp(await readBook(bookWith({ 费用: more as never }), { words: '' }), [one])
        .split('\n')
        .slice(1);
    const one = { from: '费用', by: 'Date by month', show: 'sum 金额' };
    expect(await look(one, { cells, formats })).toEqual([
      ...['日期 by month | sum 金额', '2026-01 | 5', '2026-02 | 7', 'All together | 12'],
    ]);
    const late = { from: '费用', show: 'count', where: { column: 'date', from: '2026-02-01' } };
    expect(await look(late, { cells, formats })).toEqual(['count', '1']);
    // With two of them nobody knows which is meant.
    const two = cells.map((row, r) => [...row, r ? 46090 : '付款日']);
    const both = { 'B2:B3': 'yyyy-mm-dd', 'D2:D3': 'yyyy-mm-dd' };
    const read = await readBook(bookWith({ 费用: { cells: two, formats: both } }), { words: '' });
    expect(lookUp(read, [one])).toContain('there is no column “Date by month”');
  });

  it('is answered as far as it can be read', async () => {
    const own = await read();
    const look = (one: object) => lookUp(own, [one]).split('\n').slice(1);
    // Rows and sums at once: the names of columns tell that rows are meant.
    expect(
      look({
        ...{ from: 'Orders', by: 'Amount', show: ['max', 'top 2'], where: {}, sort: '-Amount' },
        columns: ['Region', 'Amount'],
      }),
    ).toEqual(['Row | Region | Amount', '2 | North | 1234567', '3 | South | 50', '… and 2 more']);
    // A sum of nothing in particular is one of all numbers.
    expect(
      look({ from: 'Orders', by: 'Region', show: ['sum', 'count'], where: 'Amount < 100' }),
    ).toEqual([
      'Region | sum Amount | count',
      'South | 50 | 1',
      'North | 25.5 | 1',
      'East | 5 | 1',
      'All together | 80.5 | 3',
    ]);
    expect(look({ from: 'Orders', show: ['sum Profit', 'max Amount'] })).toEqual([
      ...[
        'max Amount',
        '1234567',
        '“sum Profit” isn’t in it: the columns are Date, Region, Amount',
      ],
    ]);
    expect(lookUp(own, [{ from: 'Orders', show: 'sum Profit' }])).toContain('isn’t one of sum');
  });

  it('is nothing but the selected cells, when only those are to be seen', async () => {
    const seen = onlySeen(await read(), [parseArea('Orders!A1:B3', '')!]);
    const text = bookListing(seen);
    expect(text).toContain('North');
    expect(text).not.toMatch(/1234567|Amount|East|Price list/);
    expect(lookUp(seen, ['Orders!C2', { from: 'Orders', show: 'count' }])).not.toContain('1234567');
  });

  it('names the sheets that have to be read whole', async () => {
    const own = await read();
    expect(sheetsNeeded([{ op: 'set', range: 'B2' }], own)).toEqual(['Orders']);
    expect(sheetsNeeded([{ op: 'set', range: "'Price list'!A2", value: 1 }], own)).toEqual([
      'Price list',
    ]);
    expect(sheetsNeeded([{ from: 'price list', show: 'count' }], own)).toEqual(['Price list']);
    expect(sheetsNeeded([], own)).toEqual([]);
  });
});

describe('figures in answers and cells', () => {
  it('are from the cells, or worked out from what is said', async () => {
    const own = await read();
    const told = ['sum Amount\nNorth | 1234592.5\nSouth | 50'];
    const say = (text: string) => unfounded(text, told, own);
    expect(say('North has 1,234,592.5, about 1.23 million or 123 万, and South 50.')).toEqual([]);
    expect(say('South has 50 and one order is 25.5: together 75.5, half of it in one.')).toEqual(
      [],
    );
    expect(say('25.5 is 51% of 50, 24.5 less than it (Orders!C4), in 2026.')).toEqual([]);
    expect(say('Together it is 1,300,417, or 37% more.')).toEqual(['1,300,417', '37%']);
  });

  it('are asked about when the model fills them into a table by itself', async () => {
    const own = await read();
    const heard = async (operations: unknown[], ...told: string[]) =>
      unheardNumbers((await asked(book(), operations)).changes, told, own);
    const people = { op: 'column', name: 'People', values: [830, 610, 830, 1290] };
    expect(await heard([people])).toEqual(['830', '610', '1290']);
    expect(await heard([people], 'North has 830 people, South 610, East 1,290')).toEqual([]);
    expect(
      await heard([
        { op: 'column', name: 'Twice', formula: '=C2*2' },
        { op: 'set', range: 'E1:E3', values: [7, '2026-05-01', 50] },
        { op: 'sheet', name: 'Plan', headers: ['a'], rows: [[777]] },
        { op: 'compute', range: 'C2:C5', times: 1.05 },
      ]),
    ).toEqual([]);
    // Numbers within texts are there as well.
    const texts = bookWith({ S: [['Size'], ['250'], ['1,480 pcs'], ['x']] });
    const written = await asked(texts, [
      { op: 'set', range: 'A2', value: 250 },
      { op: 'column', name: 'Pieces', values: [null, 1480, 1490] },
    ]);
    const seen = await readBook(texts, { words: '' });
    expect(unheardNumbers(written.changes, [], seen)).toEqual(['1490']);
  });
});
