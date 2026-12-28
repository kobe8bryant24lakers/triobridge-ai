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
      '{"from":"Orders","by":"Region","show":["sum Amount","count"]}, from Orders!A1:C5, 4 of 4 rows\nRegion | sum Amount | count\nNorth | 1234592.5 | 2\nSouth | 50 | 1\nEast | 5 | 1',
      '{"from":"Orders","show":"average Amount","where":{"column":"Amount","below":1000}}, from Orders!A1:C5, 3 of 4 rows\naverage Amount\n26.8333333333',
      '{"from":"Orders","by":"Date by month","show":"count"}, from Orders!A1:C5, 4 of 4 rows\nDate by month | count\n2026-01 | 2\n2026-02 | 1\n2026-03 | 1',
      'Costs!A1: there is no sheet “Costs”. The sheets are “Orders”, “Price list”',
    ]);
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
  });
});
