import { describe, expect, it } from 'vitest';
import { Grid } from '../src/workbook/grid';
import { memoryWorkbook } from '../src/workbook/memory';
import { blocksOn } from '../src/workbook/profile';
import { columnNamed, grouped, readCondition, readShow, rowsWhere } from '../src/workbook/query';
import { parseArea } from '../src/workbook/refs';
import type { CellsRead, Entry } from '../src/workbook/types';

async function table(cells: Entry[][], formats?: Record<string, string>) {
  const book = memoryWorkbook([{ name: 'S', cells, formats }]);
  const { id, sheets } = await book.overview();
  const { replies } = await book.run([{ do: 'cells', sheet: 'S', range: sheets[0].used! }], id);
  const grid = new Grid(parseArea(sheets[0].used!, 'S')!, replies[0] as CellsRead);
  return { grid, block: blocksOn(grid, sheets[0])[0] };
}
const sales = () =>
  table(
    [
      ['Date', 'Region', 'Status', 'Revenue'],
      [46023, 'North', 'Paid', 100],
      [46030, 'South', 'Open', 50],
      [46060, 'north', 'Paid', 30],
      [46061, 'South', 'Cancelled', 20],
      [46062, null, 'Paid', 5],
      ['Total', null, null, '=SUM(D2:D6)'],
    ],
    { 'A2:A6': 'yyyy-mm-dd' },
  );

describe('sums over all rows', () => {
  it('group by what Excel takes for the same, the total row left out', async () => {
    const { grid, block } = await sales();
    const { headers, rows } = grouped(grid, block, {
      by: ['Region'],
      show: ['sum Revenue', 'count'],
    });
    expect(headers).toEqual(['Region', 'sum Revenue', 'count']);
    expect(rows).toEqual([
      ['North', 130, 2],
      ['South', 70, 2],
      [null, 5, 1],
    ]);
  });

  it('group dates by month, and take only some rows', async () => {
    const { grid, block } = await sales();
    expect(
      grouped(grid, block, {
        ...{ by: ['Date by month'], show: ['sum Revenue', 'average of Revenue', 'max Revenue'] },
        where: { column: 'Status', not: 'Cancelled' },
      }).rows,
    ).toEqual([
      ['2026-01', 150, 75, 100],
      ['2026-02', 35, 17.5, 30],
    ]);
    // Without groups there is one row.
    expect(
      grouped(grid, block, { show: ['sum Revenue'], where: [{ column: 'Status', is: 'paid' }] })
        .rows,
    ).toEqual([[135]]);
  });

  it('put names of months, quarters and days in their order', async () => {
    const order = async (names: string[]) => {
      const book = memoryWorkbook([
        { name: 'S', cells: [['When', 'N'], ...names.map((name, i) => [name, i + 1])] },
      ]);
      const { id, sheets } = await book.overview();
      const { replies } = await book.run([{ do: 'cells', sheet: 'S', range: sheets[0].used! }], id);
      const grid = new Grid(parseArea(sheets[0].used!, 'S')!, replies[0] as CellsRead);
      const [block] = blocksOn(grid, sheets[0]);
      return grouped(grid, block, { by: 'When', show: 'sum N' }).rows.map(([name]) => name);
    };
    expect(await order(['May', 'Feb', 'Sept', 'Jan'])).toEqual(['Jan', 'Feb', 'May', 'Sept']);
    expect(await order(['March', 'December', 'August'])).toEqual(['March', 'August', 'December']);
    expect(await order(['10月', '2月', '11月', '1月'])).toEqual(['1月', '2月', '10月', '11月']);
    expect(await order(['十二月', '三月', '十月'])).toEqual(['三月', '十月', '十二月']);
    expect(await order(['2026年1月', '2025年12月', '2025年2月'])).toEqual([
      ...['2025年2月', '2025年12月', '2026年1月'],
    ]);
    expect(await order(['Jan 2026', 'Dec 2025'])).toEqual(['Dec 2025', 'Jan 2026']);
    expect(await order(['Q3', 'Q1', 'Q2'])).toEqual(['Q1', 'Q2', 'Q3']);
    expect(await order(['第四季度', '第二季度'])).toEqual(['第二季度', '第四季度']);
    expect(await order(['Wed', 'Mon', 'Sunday'])).toEqual(['Mon', 'Wed', 'Sunday']);
    expect(await order(['周日', '周三', '周一'])).toEqual(['周一', '周三', '周日']);
    // Anything else among them, and the largest comes first.
    expect(await order(['May', 'Jan', 'Ann'])).toEqual(['Ann', 'Jan', 'May']);
  });

  it('find rows by what is in them', async () => {
    const { grid, block } = await sales();
    const rows = (where: unknown) => rowsWhere(grid, block, readCondition(where, block)!);
    expect(rows({ column: 'Status', is: 'cancelled' })).toEqual([5]);
    expect(rows({ column: 'Revenue', above: 20, below: 100 })).toEqual([3, 4]);
    expect(rows({ column: 'Region', blank: true })).toEqual([6]);
    expect(rows({ column: 'Region', contains: 'OUT' })).toEqual([3, 5]);
    expect(rows({ column: 'Date', from: '2026-02-01' })).toEqual([4, 5, 6]);
    expect(
      rows([
        { column: 'Status', is: ['Paid', 'Open'] },
        { column: 'B', is: 'South' },
      ]),
    ).toEqual([3]);
  });

  it('find rows however a model puts the condition', async () => {
    const { grid, block } = await sales();
    const rows = (where: unknown) => rowsWhere(grid, block, readCondition(where, block)!);
    for (const [given, found] of [
      [{ column: 'Revenue', is: 'below', value: 30 }, [5, 6]],
      [{ column: 'Revenue', op: '<', value: 30 }, [5, 6]],
      [{ column: 'Revenue', is: '< 30' }, [5, 6]],
      [{ column: 'Revenue', operator: 'at least', value: '50' }, [2, 3]],
      [{ column: 'Revenue', gte: 50 }, [2, 3]],
      [{ column: 'Revenue', between: [20, 50] }, [3, 4, 5]],
      [{ column: 'Revenue', is: 'between', value: [20, 50] }, [3, 4, 5]],
      [{ column: 'Status', is: 'not', value: 'Paid' }, [3, 5]],
      [{ column: 'Status', value: 'open' }, [3]],
      [{ column: 'Status', in: ['Open', 'Cancelled'] }, [3, 5]],
      [{ column: 'Region', is: 'empty' }, [6]],
      [{ column: 'Date', is: 'after', value: '2026-02-07' }, [5, 6]],
      // Words that are in the column mean themselves.
      [{ column: 'Status', is: 'Paid', value: true }, [2, 4, 6]],
    ] as [Record<string, unknown>, number[]][])
      expect([given, rows(given)]).toEqual([given, found]);
  });

  it('go by the order that names of months have', async () => {
    const months = ['Mar', 'Jan', 'Jun', 'Feb', 'April', null];
    const { grid, block } = await table([['Month', 'Units'], ...months.map((m, i) => [m, i])]);
    const rows = (where: unknown) => rowsWhere(grid, block, readCondition(where, block));
    expect(rows({ column: 'Month', from: 'Feb', to: 'April' })).toEqual([2, 5, 6]);
    // “is” and “to” are the first and the last one.
    expect(rows({ column: 'Month', is: 'January', to: 'March' })).toEqual([2, 3, 5]);
    expect(rows({ column: 'Units', is: 1, to: 3 })).toEqual([3, 4, 5]);
    expect(() => rows({ column: 'Month', from: 'soon' })).toThrow('from needs a number or a date');
  });

  it('say what they can’t find', async () => {
    const { grid, block } = await sales();
    expect(columnNamed(block, ' revenue ')).toBe(4);
    expect(columnNamed(block, 'D')).toBe(4);
    expect(columnNamed(block, 'Profit')).toBeUndefined();
    // Other punctuation, or the name without its unit, as long as only one column is like that.
    const named = (...names: string[]) => ({
      ...block,
      columns: names.map((name, i) => ({ ...block.columns[0], name, column: i + 1 })),
    });
    const table = named(
      'order no',
      'Revenue ($)',
      '单价（元）',
      'Cost (EUR)',
      'Cost (USD)',
      'Unit price',
    );
    for (const [name, column] of [
      ...[
        ['Order no.', 1],
        ['revenue', 2],
        ['Revenue', 2],
        ['单价', 3],
        ['Unit-price', 6],
      ],
      ...[
        ['Cost', undefined],
        ['Order', undefined],
        ['Cost (USD)', 5],
      ],
    ] as [string, number | undefined][])
      expect([name, columnNamed(table, name)]).toEqual([name, column]);
    expect(readShow('sum Profit', block)).toBeUndefined();
    expect(() => grouped(grid, block, { by: ['Profit'], show: ['count'] })).toThrow(
      /no column “Profit”.*Date, Region/,
    );
    expect(() => readCondition({ column: 'Status' }, block)).toThrow(/is, not, contains/);
  });
});
