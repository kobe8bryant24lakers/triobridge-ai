import { describe, expect, it } from 'vitest';
import { changeLines, changeText } from '../src/agent/book/wording';
import { setUiLanguage } from '../src/i18n';
import { addressOf } from '../src/workbook/refs';
import type { Cell, Entry } from '../src/workbook/types';
import {
  asked,
  bookWith,
  cellsOf,
  change,
  rows,
  shown,
  written,
  type SheetsGiven,
} from './helpers/book';

const sales = (): SheetsGiven => ({
  Sales: [
    ['Region', 'Units', 'Price', 'Total'],
    ['North', 10, 4, '=B2*C2'],
    ['South', 5, 4, '=B3*C3'],
    ['East', 8, 5, '=B4*C4'],
    ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
  ],
  Notes: [['All', '=Sales!D5']],
});
const only = async (sheets: SheetsGiven, op: unknown) => {
  const { refused, changes } = await asked(bookWith(sheets), [op]);
  expect(changes).toEqual([]);
  return refused.join('\n');
};

describe('what the model asks to have written', () => {
  it('puts values and one formula for many cells where they are meant', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'set', range: 'C2:C4', values: [5, 6, 7] },
      { op: 'set', range: 'F2:F4', formula: '=D2/D$5', format: 'percent' },
      { op: 'set', range: 'F1', value: 'Share' },
      {
        op: 'set',
        range: 'A7:B8',
        values: [
          ['Date', '2026-03-05'],
          ['Code', '00123'],
        ],
      },
    ]);
    expect(changes.map(({ kind, id, op }) => [kind, id, op])).toEqual([
      ...[
        ['set', 'c1', 0],
        ['set', 'c2', 1],
        ['set', 'c3', 2],
        ['set', 'c4', 3],
      ],
    ]);
    expect(written(book, 'C1:F5')).toEqual([
      ['Price', 'Total', null, 'Share'],
      [5, '=B2*C2', null, '=D2/D$5'],
      [6, '=B3*C3', null, '=D3/D$5'],
      [7, '=B4*C4', null, '=D4/D$5'],
      [null, '=SUM(D2:D4)', null, null],
    ]);
    expect(cellsOf(book, 'F2').formats[0].code).toBe('0.0%');
    expect(shown(book, 'A7:B8')).toEqual([
      ['Date', 46086],
      ['Code', '00123'],
    ]);
  });

  it('reads full-width signs, names of columns and whole columns', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'set', range: 'E2:E4', formula: '＝Units*[Price]' },
      { op: 'set', range: 'C:C', value: 9 },
    ]);
    expect(written(book, 'C1:E5')).toEqual([
      ['Price', 'Total', null],
      [9, '=B2*C2', '=B2*C2'],
      [9, '=B3*C3', '=B3*C3'],
      [9, '=B4*C4', '=B4*C4'],
      [null, '=SUM(D2:D4)', null],
    ]);
  });

  it('takes a formula that was written for the row of the names as one for the values', async () => {
    for (const formula of ['=B1*C1', '=[B1]*[C1]', '=IFERROR(B1*C1,0)', '=B2*C2']) {
      const book = bookWith(sales());
      await change(book, [{ op: 'set', range: 'Sales!D1:D4', formula }]);
      const plain = formula.includes('IFERROR') ? '=IFERROR(B2*C2,0)' : '=B2*C2';
      expect([formula, ...written(book, 'D1:D2').flat()]).toEqual([formula, 'Total', plain]);
    }
    const book = bookWith(sales());
    await change(book, [
      { op: 'set', range: 'C1:C4', formula: '=ROUND(C1*1.1,1)' },
      // One cell may show a name, and with a $ the names are meant.
      { op: 'set', cell: 'F3', value: '=B1' },
      { op: 'set', range: 'G2:G4', formula: '=B$1&A2' },
    ]);
    expect(shown(book, 'C2:C4').flat()).toEqual([4.4, 4.4, 5.5]);
    expect(written(book, 'F3')).toEqual([['=B1']]);
    expect(written(book, 'G2')).toEqual([['=B$1&A2']]);
  });

  it('knows the names of columns in any cell of the sheet', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'set', cell: 'F8', value: '=SUM([Units])' },
      { op: 'set', range: 'F9:G9', values: [['Average', '=AVERAGE(Price)']] },
      // Beside a row it is that row’s cell, whatever else is there without a name.
      { op: 'set', range: 'F2:F4', formula: '=[Units]*2' },
      { op: 'set', range: 'G2:G4', formula: '=[Units]*3' },
      { op: 'set', cell: 'H3', value: '=[Units]*[Price]' },
    ]);
    expect(written(book, 'F2:H4')).toEqual([
      ['=B2*2', '=B2*3', null],
      ['=B3*2', '=B3*3', '=B3*C3'],
      ['=B4*2', '=B4*3', null],
    ]);
    expect(written(book, 'F8:G9')).toEqual([
      ['=SUM($B$2:$B$4)', null],
      ['Average', '=AVERAGE($C$2:$C$4)'],
    ]);
    expect(await only(sales(), { op: 'set', cell: 'F9', value: '=[Units]*2' })).toContain(
      '[Units] is the cell of a row, and F9 is beside none of Sales!A1:D5',
    );
  });

  it('means the table that the cell is beside, and a name of the workbook before a column', async () => {
    const book = bookWith({
      S: [
        ['Item', 'Amount', null, 'Item', 'Amount', null, null],
        ['a', 1, null, 'c', 10, null, null],
        ['b', 2, null, 'd', 20, null, null],
        [],
        [null, null, null, null, null, null, '=IF(B2>1,"Paid",Rate)'],
      ],
    });
    const overview = await book.overview();
    book.overview = async () => ({ ...overview, names: [{ name: 'Item', refers: '=S!$A$1' }] });
    await change(book, [
      { op: 'set', cell: 'F2', value: '=[Amount]*2' },
      { op: 'set', cell: 'F3', value: '=IF(Item="Item",[Amount],0)' },
      // It stands in a formula, so there is one. In quotes it is a text.
      { op: 'set', cell: 'H2', value: '=Rate*2' },
      { op: 'set', cell: 'H3', value: '=IF(D3=Paid,A,B)' },
    ]);
    expect(written(book, 'F2:F3')).toEqual([['=E2*2'], ['=IF(Item="Item",E3,0)']]);
    expect(written(book, 'H2:H3')).toEqual([['=Rate*2'], ['=IF(D3="Paid","A","B")']]);
  });

  it('works out a formula in its own cells, where it is about what is in them', async () => {
    const book = bookWith({
      P: {
        cells: [
          ['Item', 'Price', 'Units', 'Due', 'Day'],
          ['beans ', 13.546, 4, '=B2*C2', '2026-03-05'],
          ['Cup', 2.51, 10, '=B3*C3', '2026-03-06'],
          [null, 'n/a', 1, null, null],
        ],
      },
    });
    const { changes } = await change(book, [
      { op: 'set', range: 'P!Price', formula: '=ROUND([Price],1)' },
      { op: 'set', range: 'A2:A4', formula: '=UPPER(TRIM(A2))' },
      // One that is there goes into the new one.
      { op: 'set', range: 'D2:D3', formula: '=ROUND(D2,0)' },
      { op: 'set', range: 'E2:E4', formula: '=DATEVALUE(E2)' },
    ]);
    expect(written(book, 'A2:E4')).toEqual([
      ['BEANS', 13.5, 4, '=ROUND((B2*C2),0)', 46086],
      ['CUP', 2.5, 10, '=ROUND((B3*C3),0)', 46087],
      // What would be an error, or nothing, stays as it is.
      [null, 'n/a', 1, null, null],
    ]);
    expect(cellsOf(book, 'E2').formats[0].code).toBe('yyyy-mm-dd');
    expect(changes.map(({ kind }) => kind)).toEqual(['compute', 'compute', 'compute', 'compute']);
    expect(changes[0].preview?.cells?.slice(0, 1)).toEqual([
      { at: 'B2', was: '13.546', now: '13.5' },
    ]);
    setUiLanguage('en');
    expect(changeText(changes[0])).toBe('P!B2:B4: each worked out as =ROUND(B2,1), 2 cells');
    setUiLanguage('zh-CN');
    expect(changeText(changes[0])).toBe('P!B2:B4：按 =ROUND(B2,1) 逐格换算，共 2 格');
    // A sum of the column in one of its cells goes round in circles.
    expect(await only(sales(), { op: 'set', range: 'B2:B4', formula: '=B2/SUM(B2:B4)' })).toContain(
      'its own cell',
    );
  });

  it('says where a text is that is looked for in the wrong column', async () => {
    const replace = { op: 'replace', range: 'Sales!Units', find: 'th', with: 'TH' };
    expect(await only(sales(), replace)).toContain(
      '“th” isn’t in Sales!B2:B4, but in Sales!A2:A4 (Region), 2 cells',
    );
    expect(await only(sales(), { ...replace, find: 'zz' })).toContain('Formulas aren’t searched');
  });

  it('says which column was tidy already, and that a condition may not be needed', async () => {
    const { needless } = await asked(bookWith(sales()), [
      { op: 'clean', range: 'B1:B4', do: ['spaces'] },
    ]);
    expect(needless).toEqual([
      'clean: all of Sales!B1:B4 was checked, which is the column Units, and there is nothing to tidy like that',
    ]);
    const where = { column: 'Region', is: '2024' };
    expect(
      await only(sales(), { op: 'summarize', from: 'Sales', by: 'Region', to: 'New', where }),
    ).toContain('If all rows are meant, leave where out. If only such rows are, say');
    // Not for what deletes rows.
    expect(await only(sales(), { op: 'delete', table: 'Sales', where })).not.toContain('all rows');
  });

  it('writes a formula that only is a text or a number as what it is', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'set', range: 'Sales!A2', formula: '="N ""1"""' },
      { op: 'column', table: 'Sales', name: 'Year', formula: '="2026 A"' },
      { op: 'set', range: 'H2:H3', values: [['="00123"'], ['=5']] },
      { op: 'set', range: 'Sales!A3', formula: '="South"' },
    ]);
    expect(changes).toHaveLength(3);
    expect(written(book, 'A2:E3')).toEqual([
      ['N "1"', 10, 4, '=B2*C2', '2026 A'],
      ['South', 5, 4, '=B3*C3', '2026 A'],
    ]);
    expect(written(book, 'H2:H3')).toEqual([['00123'], [5]]);
  });

  it('puts a new column where it is said to go, however that is said', async () => {
    for (const where of [
      { after: 'Units' },
      { position: 'after', column: 'Units' },
      { position: 'before Price' },
      { position: 'after', of: 'Units' },
    ]) {
      const book = bookWith(sales());
      await change(book, [{ op: 'column', table: 'Sales', name: 'New', value: 1, ...where }]);
      expect([where, shown(book, 'A1:E1')]).toEqual([
        where,
        [['Region', 'Units', 'New', 'Price', 'Total']],
      ]);
    }
  });

  it('makes the chart that is given with a summary, of any kind of columns', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      {
        ...{ op: 'summarize', from: 'Sales', by: 'Region', show: ['sum Units'], to: 'By region' },
        chart: {
          type: 'clustered column',
          labels: 'Region',
          values: ['sum Units'],
          title: 'Units',
        },
      },
    ]);
    expect(changes.map(({ kind, id }) => [kind, id])).toEqual([
      ['summary', 'c1'],
      ['chart', 'c1b'],
    ]);
    const { charts } = book.info().sheets.find(({ name }) => name === 'By region')!;
    expect(charts).toMatchObject([{ title: 'Units', type: 'column' }]);
  });

  it('takes a share for what it is, though the formula makes percents of it', async () => {
    const book = bookWith(sales());
    await change(book, [
      ...['=([Units]/[Price])*100', '=IFERROR([Units]/[Price]*100,"")', '=100*[Units]/[Price]'].map(
        (formula, i) => ({
          op: 'column',
          table: 'Sales',
          name: `S${i}`,
          formula,
          format: 'percent',
        }),
      ),
      // Without the format it is as it says.
      { op: 'column', table: 'Sales', name: 'Of 100', formula: '=[Units]/[Price]*100' },
    ]);
    expect(written(book, 'E2:H2')).toEqual([
      ['=(B2/C2)', '=IFERROR(B2/C2,"")', '=B2/C2', '=B2/C2*100'],
    ]);
    // Rounded to a tenth of a percent.
    const formula = '=ROUND([Units]/[Price]*100,1)';
    await change(book, [{ op: 'set', range: 'E2:E4', formula, format: '0.0%' }]);
    expect(written(book, 'E2')).toEqual([['=ROUND(B2/C2,3)']]);
  });

  it('takes values for the rows of a column whose name is in the range as well', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'set', range: 'A1:A4', values: [['N'], ['S'], ['E']] }]);
    expect(shown(book, 'A1:A5').flat()).toEqual(['Region', 'N', 'S', 'E', 'Total']);
  });

  it('looks up for the table at hand when none is named', async () => {
    const book = bookWith({
      Orders: [
        ['No.', 'Item'],
        ['D1', 'Beans'],
        ['D2', 'Cup'],
      ],
      Prices: [
        ['Item', 'Price'],
        ['Cup', 3],
        ['Beans', 12],
      ],
    });
    await change(book, [{ op: 'lookup', name: 'Price', from: 'Prices', by: 'Item' }]);
    expect(shown(book, 'A1:C3')).toEqual([
      ['No.', 'Item', 'Price'],
      ['D1', 'Beans', 12],
      ['D2', 'Cup', 3],
    ]);
  });

  it('fills a range with one formula for each of its columns', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'set', range: 'F2:G4', values: [['=B2*2', '=C2*3']] },
      // Each in a row of its own, as models also write it.
      { op: 'set', range: 'I2:J4', values: [['=B2*2'], ['=C2*3']] },
    ]);
    const filled = [2, 3, 4].map((row) => [`=B${row}*2`, `=C${row}*3`]);
    expect(written(book, 'F2:G4')).toEqual(filled);
    expect(written(book, 'I2:J4')).toEqual(filled);
    expect(
      await only(sales(), { op: 'set', range: 'F2:G4', values: [['=B2*2'], ['=C2*3'], [1]] }),
    ).toContain('values has 3 rows and 1 columns');
  });

  it('takes the plain spelling for all, even where most cells have a space too many', async () => {
    const book = () =>
      bookWith({
        S: [
          ['区域', '状态', 'Units'],
          ...[
            ['华东 ', '进行 中', 1],
            ['华东 ', '进行 中', 2],
            ['华东', '进行中', 3],
          ],
          ...[
            ['华南', '北京 上海', 4],
            ['华南', '完成', 5],
          ],
        ],
      });
    const tidy = [
      ['华东', '进行中'],
      ['华东', '进行中'],
      ['华东', '进行中'],
      // A space between two words of a label that nobody writes without it is meant.
      ['华南', '北京 上海'],
      ['华南', '完成'],
    ];
    for (const op of [
      { op: 'clean', range: 'S' },
      { op: 'clean', range: 'S', do: ['spaces'] },
    ]) {
      const one = book();
      await change(one, [op]);
      expect(shown(one, 'A2:B6')).toEqual(tidy);
    }
  });

  it('leaves what is in quotes as it is, brackets and dates too', async () => {
    const wide = ['Time', 'B', 'C', 'D', 'E', 'F', 'G', 'Hours'];
    const book = bookWith({ S: [wide, wide.map((_, i) => i + 1), wide.map((_, i) => i + 2)] });
    await change(book, [
      { op: 'column', name: 'Shown', formula: '=TEXT([Time],"[h]:mm")&"[Hours] 2026-03-15"' },
      { op: 'set', cell: 'A5', value: '=TEXT(SUM([Time]),"[h]:mm")' },
    ]);
    expect(written(book, 'I2')).toEqual([['=TEXT(A2,"[h]:mm")&"[Hours] 2026-03-15"']]);
    expect(written(book, 'A5')).toEqual([['=TEXT(SUM($A$2:$A$3),"[h]:mm")']]);
  });

  it('reads the quotes and signs of other places in a formula', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'set', range: 'F2:F4', formula: '=IF([Units]≥8,“很多，真的”,“少”)' },
      { op: 'set', range: 'G2:G4', formula: "=IF([Region]='North',[Units]×2,‘Sales’!B2−1)" },
      { op: 'set', range: 'H2', formula: '=IF(A2≠"≥ 5","a “b” c",\'Notes\'!B1)' },
      { op: 'highlight', range: 'Sales!Units', when: '≥ 8', fill: 'green' },
    ]);
    expect(written(book, 'F2:H2')).toEqual([
      [
        '=IF(B2>=8,"很多，真的","少")',
        '=IF(A2="North",B2*2,\'Sales\'!B2-1)',
        '=IF(A2<>"≥ 5","a “b” c",\'Notes\'!B1)',
      ],
    ]);
    expect(book.sheets[0].rules[0].rule.when).toEqual({ is: 'at least', value: 8 });
  });

  it('finds the cells of a column by its name, on any sheet', async () => {
    const book = bookWith({
      ...sales(),
      'Old ones': [
        ['Name', 'Units'],
        ['a', 1],
        ['b', 2],
      ],
    });
    const { changes } = await asked(book, [
      { op: 'compute', range: 'Sales!Price', times: 2 },
      { op: 'compute', range: 'Sales[Units]', plus: 1 },
      { op: 'compute', range: "'Old ones'!Units", plus: 1 },
    ]);
    expect(changes.map(({ at }) => at && addressOf(at))).toEqual([
      ...['Sales!C2:C4', 'Sales!B2:B4', "'Old ones'!B2:B3"],
    ]);
  });

  it('says why something can’t be written', async () => {
    expect(await only(sales(), { op: 'set', range: 'B2', formula: '=SUM(B1:B5)' })).toContain(
      'its own cell',
    );
    expect(await only(sales(), { op: 'set', range: 'F2', formula: '=Costs!B2' })).toContain(
      '“Costs”, which isn’t there',
    );
    expect(await only(sales(), { op: 'set', range: 'F2', formula: '=SUM(B2:B4' })).toMatch(
      /can’t be used|isn’t a formula/,
    );
    expect(await only(sales(), { op: 'set', range: 'F2:F4', values: [1, 2] })).toContain('2 rows');
    expect(await only(sales(), { op: 'set', range: 'A8' })).toContain('value');
    expect(await only(sales(), { op: 'set', value: 1 })).toContain('range is missing');
    expect(await only(sales(), { op: 'paint', range: 'A8' })).toContain('no such operation');
    // Only the first cell was named, and there is something beside it.
    expect(await only(sales(), { op: 'set', range: 'A3', values: [['x', 1]] })).toContain(
      'Name the whole range',
    );
    expect(
      await only({ Data: { cells: [['a']], locked: true } }, { op: 'set', range: 'A2', value: 1 }),
    ).toContain('is protected');
  });

  it('counts the formulas that values are written over', async () => {
    const { changes } = await asked(bookWith(sales()), [
      { op: 'set', range: 'D2:D4', values: [1, 2, 3] },
    ]);
    expect(changes[0]).toMatchObject({ kind: 'set', lost: 3 });
  });
});

describe('a new column', () => {
  it('takes a formula for the first row, the looks beside it and a place in the total', async () => {
    const book = bookWith({
      Sales: {
        ...{ cells: sales().Sales as Cell[][] },
        formats: { 'C2:C4': '$0.00', 'D2:D5': '$#,##0.00' },
      },
    });
    await change(book, [
      { op: 'column', table: 'Sales!A1:D5', name: 'Cost', formula: '=Total*0.6' },
      { op: 'column', table: 'Sales', name: 'Margin', formula: '=(D2-E2)/D2', format: 'percent' },
    ]);
    expect(written(book, 'D1:F5')).toEqual([
      ['Total', 'Cost', 'Margin'],
      ['=B2*C2', '=D2*0.6', '=(D2-E2)/D2'],
      ['=B3*C3', '=D3*0.6', '=(D3-E3)/D3'],
      ['=B4*C4', '=D4*0.6', '=(D4-E4)/D4'],
      ['=SUM(D2:D4)', '=SUM(E2:E4)', '=(D5-E5)/D5'],
    ]);
    expect(shown(book, 'F2:F5')).toEqual([[0.4], [0.4], [0.4], [0.4]]);
    expect(cellsOf(book, 'E2:F5').formats).toEqual([
      { range: 'E2:E5', code: '$#,##0.00' },
      { range: 'F2:F5', code: '0.0%' },
    ]);
  });

  it('makes room between others, and everything follows', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'column', name: 'Reduced', after: 'Price', formula: '=C2*0.9' },
      // Cells are named as the workbook was shown: D was the total.
      { op: 'set', range: 'D1', value: 'Sum' },
      { op: 'set', range: 'F2:F4', formula: '=D2' },
    ]);
    expect(written(book, 'A1:G5')).toEqual([
      ['Region', 'Units', 'Price', 'Reduced', 'Sum', null, null],
      ['North', 10, 4, '=C2*0.9', '=B2*C2', null, '=E2'],
      ['South', 5, 4, '=C3*0.9', '=B3*C3', null, '=E3'],
      ['East', 8, 5, '=C4*0.9', '=B4*C4', null, '=E4'],
      ['Total', '=SUM(B2:B4)', null, null, '=SUM(E2:E4)', null, null],
    ]);
    expect(changes.map(({ at }) => at?.left)).toEqual([4, 5, 7]);
    expect(written(book, 'Notes!B1')).toEqual([['=Sales!E5']]);
  });

  it('moves what stands beside the table, and only that', async () => {
    const book = bookWith({
      Data: [
        ['Name', 'Units', null, 'Legend'],
        ['A', 1, null, 'x'],
        ['B', 2, null, 'y'],
        [],
        ['Other', 'things', 'stand', 'here'],
      ],
    });
    await change(book, [{ op: 'column', table: 'Data!A1:B3', name: 'Twice', formula: '=B2*2' }]);
    expect(written(book, 'A1:E5')).toEqual([
      ['Name', 'Units', 'Twice', null, 'Legend'],
      ['A', 1, '=B2*2', null, 'x'],
      ['B', 2, '=B3*2', null, 'y'],
      [null, null, null, null, null],
      ['Other', 'things', 'stand', 'here', null],
    ]);
  });

  it('can have a value for each row, and has to fit', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'column', name: 'Lead', values: ['Ann', 'Ben', 'Cy'] }]);
    expect(shown(book, 'E1:E5')).toEqual([['Lead'], ['Ann'], ['Ben'], ['Cy'], [null]]);
    expect(await only(sales(), { op: 'column', name: 'Lead', values: ['Ann'] })).toContain(
      '3 rows',
    );
    expect(await only(sales(), { op: 'column', name: 'price', value: 1 })).toContain('already');
    expect(await only(sales(), { op: 'column', name: 'x', after: 'Cost', value: 1 })).toContain(
      'Its columns are Region, Units, Price, Total',
    );
  });
});

describe('rows', () => {
  it('are added above the total, with the formulas of the others', async () => {
    const book = bookWith(sales());
    await change(book, [
      {
        ...{ op: 'append', table: 'Sales' },
        rows: [{ Region: 'West', Units: 7, Price: 3 }, ['Center', 1, 2, '=B6*C6']],
      },
    ]);
    expect(written(book, 'A4:D7')).toEqual([
      ['East', 8, 5, '=B4*C4'],
      ['West', 7, 3, '=B5*C5'],
      ['Center', 1, 2, '=B6*C6'],
      ['Total', '=SUM(B2:B6)', null, '=SUM(D2:D6)'],
    ]);
    expect(shown(book, 'Notes!B1')).toEqual([[123]]);
    expect(await only(sales(), { op: 'append', table: 'Sales', rows: [{ Land: 'x' }] })).toContain(
      'no column “Land”',
    );
  });

  it('are put between others, with what goes into them', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'insert', rows: '3:3' },
      { op: 'set', range: 'A3:D3', values: [['West', 7, 3, '=B3*C3']] },
      // This one is about a row that was there.
      { op: 'set', range: 'B4', value: 80 },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['set', 'rows']);
    expect(written(book, 'A2:D6')).toEqual([
      ['North', 10, 4, '=B2*C2'],
      ['West', 7, 3, '=B3*C3'],
      ['South', 5, 4, '=B4*C4'],
      ['East', 80, 5, '=B5*C5'],
      ['Total', '=SUM(B2:B5)', null, '=SUM(D2:D5)'],
    ]);
  });

  it('go by number, by what is in them, when they are empty or come again', async () => {
    const data = (): SheetsGiven => ({
      Data: [
        ['Name', 'State', 'Units'],
        ['Ann', 'open', 1],
        ['Ben', 'paid', 2],
        [null, null, null],
        ['ann ', 'Open', 1],
        ['Cy', 'late', 4],
        ['Ben', 'paid', 5],
      ],
    });
    let book = bookWith(data());
    await change(book, [{ op: 'delete', rows: [3, '6:6'] }]);
    expect(shown(book, 'A2:A5')).toEqual([['Ann'], [null], ['ann '], ['Ben']]);
    book = bookWith(data());
    await change(book, [
      { op: 'delete', rows: 'empty' },
      { op: 'delete', where: { column: 'State', is: 'late' } },
      { op: 'dedupe', table: 'Data' },
    ]);
    expect(shown(book, 'A1:C5')).toEqual([
      ['Name', 'State', 'Units'],
      ['Ann', 'open', 1],
      ['Ben', 'paid', 2],
      ['Ben', 'paid', 5],
      [null, null, null],
    ]);
    book = bookWith(data());
    await change(book, [{ op: 'dedupe', by: ['Name'] }]);
    expect(shown(book, 'A2:A6')).toEqual([['Ann'], ['Ben'], [null], ['Cy'], [null]]);
    expect(await only(data(), { op: 'delete', where: { column: 'State', is: 'x' } })).toContain(
      'no row',
    );
    // A condition that says nothing doesn't mean every row.
    for (const where of [{}, [], null, ''])
      expect(await only(data(), { op: 'delete', table: 'Data', where })).toMatch(/where|needs/);
  });

  it('are sorted without the total, by what is in the cells', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'sort', table: 'Sales', by: 'Total descending' }]);
    expect(written(book, 'A2:D5')).toEqual([
      ['North', 10, 4, '=B2*C2'],
      ['East', 8, 5, '=B3*C3'],
      ['South', 5, 4, '=B4*C4'],
      ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
    ]);
    const running: SheetsGiven = {
      Data: [
        ['Day', 'In', 'All'],
        ...rows(4, (i) => [i + 1, i * 2, i ? `=C${i + 1}+B${i + 2}` : '=B2']),
      ],
    };
    expect(await only(running, { op: 'sort', by: [{ column: 'In', descending: true }] })).toContain(
      'can’t change places',
    );
  });

  it('and columns are deleted by name or letter', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'delete', columns: ['Price'] }]);
    expect(written(book, 'A1:C2')).toEqual([
      ['Region', 'Units', 'Total'],
      ['North', 10, '=B2*#REF!'],
    ]);
  });
});

describe('what a model writes loosely', () => {
  const orders = (): SheetsGiven => ({
    Orders: [
      ['No.', 'Item', 'Units', 'Price'],
      ['D1', 'Beans', 12, null],
      ['D2', 'Filters', 150, null],
      ['D3', 'Beans', 130, null],
    ],
    Prices: [
      ['Item', 'Price'],
      ['Beans', 88],
      ['Filters', 25],
    ],
  });

  it('is a lookup that finds the same cells from every row', async () => {
    const book = bookWith(orders());
    const { changes } = await change(book, [
      { op: 'set', range: 'D2:D4', formula: '=IFERROR(VLOOKUP(B2,Prices!A2:B3,2,0),"")' },
      { op: 'column', name: 'Share', formula: '=C2/SUM(C2:C4)' },
      // A window that moves along stays one.
      { op: 'set', range: 'H3:H4', formula: '=SUM(C2:C3)' },
    ]);
    expect(changes[0]).toMatchObject({
      formula: '=IFERROR(VLOOKUP(B2,Prices!A$2:B$3,2,0),"")',
    });
    expect(shown(book, 'D2:D4')).toEqual([[88], [25], [88]]);
    expect(written(book, 'E4')).toEqual([['=C4/SUM(C$2:C$4)']]);
    expect(written(book, 'H3:H4')).toEqual([['=SUM(C2:C3)'], ['=SUM(C3:C4)']]);
  });

  it('is a date where a formula gives one', async () => {
    const book = bookWith({
      Plan: {
        cells: [
          ['Task', 'Start', 'Days'],
          ['a', 46030, 5],
          ['b', 46040, 3],
        ],
        formats: { 'B2:B3': 'd.m.yyyy' },
      },
    });
    await change(book, [
      { op: 'column', name: 'End', formula: '=[Start]+[Days]' },
      { op: 'column', name: 'Took', formula: '=[End]-[Start]' },
      { op: 'set', range: 'G2:G3', formula: '=IF(B2="","",EDATE(B2,1))' },
      { op: 'set', range: 'H2', formula: '=MAX(B2:B3)' },
    ]);
    expect(cellsOf(book, 'D2:H2').formats).toEqual([
      { range: 'D2', code: 'd.m.yyyy' },
      { range: 'E2:F2', code: 'General' },
      { range: 'G2:H2', code: 'd.m.yyyy' },
    ]);
    const plan = bookWith({ S: [] });
    await change(plan, [
      {
        ...{ op: 'sheet', name: 'Plan', headers: ['Task', 'Start', 'Days', 'End'], total: true },
        rows: [
          ['a', '2026-01-05', '5', '=[Start]+[Days]'],
          ['b', '2026-01-10', '3', '=[Start]+[Days]'],
        ],
      },
    ]);
    // Numbers in quotes are some, and dates don't add up.
    expect(written(plan, 'Plan!A2:D4')).toEqual([
      ['a', 46027, 5, '=B2+C2'],
      ['b', 46032, 3, '=B3+C3'],
      ['Total', null, '=SUM(C2:C3)', null],
    ]);
    expect(cellsOf(plan, 'Plan!B2:D2').formats).toEqual([
      { range: 'B2', code: 'yyyy-mm-dd' },
      { range: 'C2', code: 'General' },
      { range: 'D2', code: 'yyyy-mm-dd' },
    ]);
  });

  it('is rows as objects, and a new table as a table', async () => {
    const book = bookWith(orders());
    await change(book, [
      { op: 'set', range: 'B2:C3', values: [{ Item: 'Tea', Units: 1 }, { Units: 2 }] },
      { op: 'set', range: 'F1', values: [{ any: 'x', other: 2 }] },
      { op: 'table', name: 'Team', headers: ['Who', 'Role'], rows: [['Ann', 'Lead']] },
    ]);
    expect(written(book, 'B2:C3')).toEqual([
      ['Tea', 1],
      ['Filters', 2],
    ]);
    expect(written(book, 'F1:G1')).toEqual([['x', 2]]);
    expect(written(book, 'Team!A1:B2')).toEqual([
      ['Who', 'Role'],
      ['Ann', 'Lead'],
    ]);
  });

  it('is a column before the first one, or before another', async () => {
    const book = bookWith(orders());
    await change(book, [{ op: 'table', range: 'Orders', name: 'Orders' }]);
    const { changes } = await change(book, [
      { op: 'column', table: 'Orders', name: 'Row', before: 'No.', formula: '=ROW()-1' },
      { op: 'column', table: 'Orders', name: 'Unit', before: 'Price', value: 'kg' },
    ]);
    expect(changes).toMatchObject([
      { kind: 'column', at: { left: 1 } },
      { kind: 'column', at: { left: 5 } },
    ]);
    expect(shown(book, 'A1:F2')).toEqual([
      ['Row', 'No.', 'Item', 'Units', 'Unit', 'Price'],
      [1, 'D1', 'Beans', 12, 'kg', null],
    ]);
    expect(book.info().sheets[0].tables).toEqual([{ name: 'Orders', range: 'A1:F4' }]);
  });

  it('is rows whose place or values stand under another name', async () => {
    const list = (): SheetsGiven => ({
      List: [
        ['Item', 'Units'],
        ['Beans', 1],
        ['Cups', 2],
      ],
    });
    const after = async (...operations: object[]) => {
      const book = bookWith(list());
      await change(book, operations);
      return shown(book, 'A2:A5').flat();
    };
    const values = [['Tea', 3]];
    expect(await after({ op: 'insert', range: 'List!3:3', values })).toEqual([
      ...['Beans', 'Tea', 'Cups', null],
    ]);
    expect(await after({ op: 'insert', row: 2, values })).toEqual(['Tea', 'Beans', 'Cups', null]);
    expect(await after({ op: 'insert', table: 'List', rows: values, before: 3 })).toEqual([
      ...['Beans', 'Tea', 'Cups', null],
    ]);
    expect(await after({ op: 'insert', table: 'List', rows: values, after: 3 })).toEqual([
      ...['Beans', 'Cups', 'Tea', null],
    ]);
    // Without a place they go to the end.
    const [tea] = [{ Item: 'Tea', Units: 3 }];
    expect(await after({ op: 'insert', table: 'List', rows: [tea] })).toEqual([
      ...['Beans', 'Cups', 'Tea', null],
    ]);
    const book = bookWith(list());
    const { changes } = await change(book, [{ op: 'insert', range: 'A:A' }]);
    expect(shown(book, 'A1:C1')).toEqual([[null, 'Item', 'Units']]);
    setUiLanguage('en');
    expect(changeText(changes[0])).toContain('1 column inserted');
    setUiLanguage('zh-CN');
  });

  it('is a range with the name of the column, for the values under it', async () => {
    const book = bookWith(orders());
    await change(book, [{ op: 'set', range: 'D1:D4', formula: '=C2*2' }]);
    expect(written(book, 'D1:D4').flat()).toEqual(['Price', '=C2*2', '=C3*2', '=C4*2']);
    await change(book, [{ op: 'set', range: 'D1:D4', value: 5 }]);
    expect(shown(book, 'D1:D4').flat()).toEqual(['Price', 5, 5, 5]);
    // What is given for each cell goes where it is said to.
    await change(book, [
      { op: 'set', range: 'D1:D4', values: [['Cost'], [1], [2], [3]] },
      { op: 'set', range: 'F1:F4', formula: '=ROW()' },
    ]);
    expect(shown(book, 'D1:F4').map((row) => row.join())).toEqual([
      ...['Cost,,1', '1,,2', '2,,3', '3,,4'],
    ]);
  });

  it('is the sheet beside the cells, not with them', async () => {
    const book = bookWith({
      Now: [['a', 'Units']],
      Orders: [
        ['Item', 'Units', 'Notes', 'Extra'],
        ['Tea', 2, 'a', null],
        ['Cups', 1, 'b', null],
        ['Pans', 5, 'c', null],
      ],
    });
    const sheet = 'Orders';
    await change(book, [
      { op: 'sort', sheet, by: [{ column: 'Units' }] },
      { op: 'set', sheet, range: 'A2', value: 'Mugs' },
      { op: 'compute', sheet, range: 'Units', times: 2 },
      { op: 'replace', sheet, find: 'Cups', with: 'a' },
      { op: 'format', sheet, range: 'A1:C1', bold: true },
      { op: 'column', sheet, name: 'Half', formula: '=[Units]/2' },
      { op: 'delete', sheet, columns: ['Notes'] },
      { op: 'delete', from: sheet, column: 'Extra' },
      { op: 'delete', sheet, row: 4 },
    ]);
    expect(shown(book, 'Now!A1:B1')).toEqual([['a', 'Units']]);
    expect(written(book, 'Orders!A1:C4')).toEqual([
      ['Item', 'Units', 'Half'],
      ['a', 2, '=B2/2'],
      ['Mugs', 4, '=B3/2'],
      [null, null, null],
    ]);
    // Something that isn’t known doesn’t take the whole sheet with it.
    const { changes, refused } = await asked(book, [{ op: 'delete', sheet, cells: 'A1' }]);
    expect(changes).toEqual([]);
    expect(refused[0]).toContain('it needs rows, columns, where or sheet');
  });

  it('is a column of another table, or of none', async () => {
    const book = bookWith({
      'By month': [
        ['Month', 'Amount'],
        ['Jan', 10],
        ['Feb', 20],
      ],
      Orders: [
        ['Customer', 'Amount'],
        ['Ann Lee', 4],
        ['Bo Kim', 6],
      ],
    });
    const refusal = async (operation: object) =>
      (await asked(book, [operation])).refused[0].replace(/^1\. \w+: /, '');
    // Excel would take the name of no column for a mistake, and the cells would stay empty.
    const first = {
      op: 'column',
      table: 'By month',
      name: 'First',
      formula: '=LEFT([Customer],2)',
    };
    expect(await refusal(first)).toBe(
      "there is no column “Customer” in 'By month'!A1:B3. Its columns are Month, Amount. Orders!A1:B3 has one",
    );
    expect(await refusal({ op: 'set', range: 'D1', formula: '=SUM(Orders[Price])' })).toBe(
      'there is no column “Price” in Orders!A1:B3. Its columns are Customer, Amount',
    );
    const share = "=[Amount]/SUM(Orders[Amount])+SUM('By month'[Amount])";
    await change(book, [{ op: 'column', table: 'By month', name: 'Share', formula: share }]);
    expect(written(book, 'C2:C3')).toEqual([
      ['=B2/SUM(Orders!$B$2:$B$3)+SUM($B$2:$B$3)'],
      ['=B3/SUM(Orders!$B$2:$B$3)+SUM($B$2:$B$3)'],
    ]);
    // Named like a range, with the sheet before it, in a formula as well.
    await change(book, [
      { op: 'column', table: 'By month', name: 'Own', formula: "='By month'!Amount*2" },
      {
        ...{ op: 'column', table: 'By month', name: 'Sold' },
        formula: '=[Amount]/COUNTIF(Orders!Amount,"<"&[Amount])+SUM(Orders!Amount)',
      },
    ]);
    expect(written(book, 'D3:E3')).toEqual([
      ['=B3*2', '=B3/COUNTIF(Orders!$B$2:$B$3,"<"&B3)+SUM(Orders!$B$2:$B$3)'],
    ]);
    expect(await refusal({ op: 'set', range: 'G1', formula: '=SUM(Orders!Price)' })).toBe(
      'there is no column “Price” in Orders!A1:B3. Its columns are Customer, Amount',
    );
    // Those of a native table Excel knows itself, but for a rule.
    await change(book, [{ op: 'table', range: 'Orders', name: 'Sold' }]);
    await change(book, [
      { op: 'set', range: 'H1', formula: '=SUM(Sold[Amount])' },
      { op: 'highlight', range: 'B2:B3', when: '=[Amount]>MAX(Sold[Amount])' },
    ]);
    expect(written(book, 'H1')).toEqual([['=SUM(Sold[Amount])']]);
    expect(book.sheets[0].rules.map(({ rule }) => rule.when)).toEqual([
      { is: 'formula', formula: '=$B2>MAX(Orders!$B$2:$B$3)' },
    ]);
  });

  it('are values down a new column, with its name first', async () => {
    const book = bookWith(orders());
    await change(book, [{ op: 'insert', columns: 'A:A', values: ['Row', 1, 2, 3] }]);
    expect(shown(book, 'A1:B3')).toEqual([
      ['Row', 'No.'],
      [1, 'D1'],
      [2, 'D2'],
    ]);
    const { refused } = await asked(bookWith(orders()), [
      { op: 'insert', columns: 'A:A', values: [null, 1, 2, 3] },
    ]);
    expect(refused[0]).toContain('the first value is the name of the column');
  });

  it('is a column of numbers, where it is put in as a row above the names', async () => {
    const book = bookWith(orders());
    const { changes } = await change(book, [{ op: 'insert', rows: '1:1', values: [['序号']] }]);
    expect(changes).toMatchObject([{ kind: 'column', name: '序号' }]);
    expect(shown(book, 'A1:C3')).toEqual([
      ['序号', 'No.', 'Item'],
      [1, 'D1', 'Beans'],
      [2, 'D2', 'Filters'],
    ]);
    // What fills it goes with it, and is no row of its own.
    const both = bookWith(orders());
    const { changes: some } = await change(both, [
      { op: 'insert', rows: '1:1', values: [['序号']] },
      { op: 'insert', rows: '2:4', values: [[{ formula: '=ROW()-1' }]] },
    ]);
    expect(some).toHaveLength(1);
    expect(shown(both, 'A2:B3')).toEqual([
      [1, 'D1'],
      [2, 'D2'],
    ]);
    // A title is one.
    const title = bookWith(orders());
    await change(title, [{ op: 'insert', rows: '1:1', values: [['Orders 2026']] }]);
    expect(shown(title, 'A1:B2')).toEqual([
      ['Orders 2026', null],
      ['No.', 'Item'],
    ]);
  });

  it('has a date in it that Excel would take for a sum, or for a text', async () => {
    const book = bookWith({
      Sales: [
        ['Date', 'Said', 'Units'],
        [46082, '2026-03-01', 3],
        [46113, '2026-04-01', 5],
      ],
    });
    await change(book, [{ op: 'format', range: 'A2:A3', number: 'date' }]);
    await change(book, [
      { op: 'column', name: 'Late', formula: '=IF([Date]>=2026-03-15,"late","")' },
      { op: 'column', name: 'Early', formula: '=IF([Date]<"2026/3/15","early","")' },
      // What is a text there is held against a text.
      { op: 'column', name: 'Same', formula: '=IF([Said]="2026-03-01",1,0)' },
      { op: 'set', range: 'G1', formula: '=SUMIFS(C2:C3,A2:A3,">="&2026-03-15)' },
      { op: 'set', range: 'G2', formula: '=SUMIFS(C2:C3,A2:A3,">=2026-03-15")' },
      // With slashes it is one only where a date is held against it.
      { op: 'set', range: 'H1', formula: '=IF(A2>=2026/3/15,2000/12/30,1)' },
    ]);
    expect(written(book, 'H1')).toEqual([['=IF(A2>=DATE(2026,3,15),2000/12/30,1)']]);
    expect(written(book, 'D2:F2')).toEqual([
      [
        '=IF(A2>=DATE(2026,3,15),"late","")',
        '=IF(A2<DATE(2026,3,15),"early","")',
        '=IF(B2="2026-03-01",1,0)',
      ],
    ]);
    expect(shown(book, 'D2:F3')).toEqual([
      ['', 'early', 1],
      ['late', '', 0],
    ]);
    expect(shown(book, 'G1:G2')).toEqual([[5], [5]]);
  });

  it('is a text without its quotes, or a word for the same', async () => {
    const book = bookWith(orders());
    await change(book, [
      { op: 'highlight', range: 'Orders', when: '=[Item]=Beans', fill: 'green' },
      { op: 'column', name: 'Kind', formula: '=IF([Item]=Beans,"b",COUNTIF([Item],Filters))' },
      // Nothing to replace is nothing to refuse.
      { op: 'replace', range: 'Item', find: 'Beans', with: 'Beans' },
    ]);
    expect(book.sheets[0].rules.map(({ rule }) => rule.when)).toEqual([
      { is: 'formula', formula: '=$B2="Beans"' },
    ]);
    expect(shown(book, 'E2:E3')).toEqual([['b'], [1]]);
    const { refused } = await asked(book, [{ op: 'set', range: 'G1', formula: '=Turnover*2' }]);
    expect(refused[0]).toContain(
      'Turnover is no function, column or name here. A text goes in quotes',
    );
  });

  it('is room for a column that makes its own', async () => {
    const heads = async (...operations: object[]) => {
      const book = bookWith(orders());
      const { changes } = await change(book, operations);
      expect(changes.filter(({ kind }) => kind === 'column')).toHaveLength(1);
      return shown(book, 'A1:F1').flat();
    };
    const numbers = { op: 'column', table: 'Orders', name: 'Row', formula: '=ROW()-1' };
    const room = { op: 'insert', columns: 'A:A' };
    const first = ['Row', 'No.', 'Item', 'Units', 'Price', null];
    expect(await heads(room, { ...numbers, before: 'No.' })).toEqual(first);
    // Without a place of its own the column goes where the room was made.
    expect(await heads(room, numbers)).toEqual(first);
    expect(await heads({ op: 'insert', columns: 'C:C' }, numbers)).toEqual([
      ...['No.', 'Item', 'Row', 'Units', 'Price', null],
    ]);
    const last = ['No.', 'Item', 'Units', 'Price', 'Row', null];
    expect(await heads(numbers, { op: 'insert', columns: 'E:E' })).toEqual(last);
    // Any other empty column is one that is wanted.
    expect(await heads(room, { op: 'insert', columns: 'B:B' }, numbers)).toHaveLength(6);
  });

  it('is the formula of a column that has a name and nothing else', async () => {
    const book = bookWith({ Sheet1: [] });
    const { changes } = await change(book, [
      {
        ...{ op: 'table', name: 'Tasks', headers: ['Task', 'Start', 'Days', 'End', 'State'] },
        rows: [
          ['Plan', '2026-01-05', '5'],
          ['Build', '2026-01-12', '10'],
        ],
      },
      { op: 'column', table: 'Tasks', name: 'End', formula: '=[Start]+[Days]', format: 'date' },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['sheet', 'set']);
    expect(written(book, 'Tasks!A2:E3')).toEqual([
      ['Plan', 46027, 5, '=B2+C2', null],
      ['Build', 46034, 10, '=B3+C3', null],
    ]);
    expect(cellsOf(book, 'Tasks!D2:D3').formats).toEqual([{ range: 'D2:D3', code: 'yyyy-mm-dd' }]);
    // One that has something in it stays.
    const again = { op: 'column', table: 'Tasks', name: 'Days', value: 1 };
    expect((await asked(book, [again])).refused[0]).toContain('there is a column “Days” already');
  });

  it('is a table on an empty sheet, row by row, and what is done with it', async () => {
    const book = bookWith({ Sheet1: [] });
    const { changes } = await change(book, [
      {
        ...{ op: 'insert', rows: '1:3' },
        values: [
          ['Task', 'Start', 'Days', 'Code'],
          ['Plan', '2026-01-05', '5', '007'],
          ['Build', '2026-01-12', '10', '008'],
        ],
      },
      { op: 'table', range: 'Sheet1!A1:D3', name: 'Tasks' },
      { op: 'column', table: 'Tasks', name: 'End', formula: '=[Start]+[Days]', format: 'date' },
      { op: 'format', range: 'Tasks!A1:E1', bold: true },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['set', 'table', 'column', 'format']);
    expect(written(book, 'A1:E3')).toEqual([
      ['Task', 'Start', 'Days', 'Code', 'End'],
      ['Plan', 46027, 5, '007', '=B2+C2'],
      ['Build', 46034, 10, '008', '=B3+C3'],
    ]);
    expect(book.info().sheets[0].tables).toEqual([{ name: 'Tasks', range: 'A1:E3' }]);
  });

  it('is a cell or a letter in brackets, and a sign that Excel doesn’t have', async () => {
    const book = bookWith(orders());
    await change(book, [
      { op: 'column', table: 'Orders', name: 'Amount', formula: '=[C]*[D2]' },
      { op: 'column', table: 'Orders', name: 'Big', formula: '=IF([C2]==12,"yes","a==b")' },
      { op: 'highlight', range: 'Orders', when: '=[C2]=="x"', fill: 'green' },
    ]);
    expect(written(book, 'E3:F3')).toEqual([['=C3*D3', '=IF(C3=12,"yes","a==b")']]);
    expect(book.sheets[0].rules.map(({ rule }) => rule.when)).toEqual([
      { is: 'formula', formula: '=$C2="x"' },
    ]);
    // A total isn’t a column.
    await change(book, [{ op: 'total', table: 'Orders', show: 'sum Amount' }]);
    const share = { op: 'column', table: 'Orders', name: 'Share', formula: '=[Amount]/[Total]' };
    const { refused } = await asked(book, [share]);
    expect(refused[0]).toContain('The totals are in row 5: write E$5 for the one of Amount');
  });

  it('is one sheet, where it is made twice', async () => {
    const book = bookWith(sales());
    const { changes, refused } = await change(book, [
      { op: 'summarize', from: 'Sales', by: 'Region', show: 'sum Units', to: 'Sums' },
      {
        ...{ op: 'sheet', name: 'sums', headers: ['Region', 'Units'] },
        rows: [['North', '=SUMIFS(Sales!Units,Sales!Region,"North")']],
      },
    ]);
    expect(refused).toEqual([]);
    expect(changes.map(({ kind }) => kind)).toEqual(['summary']);
  });

  it('is a column of a summary in the words it was asked for', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'summarize', from: 'Sales', by: 'Region', show: ['sum Units', 'count'], to: 'Sums' },
      { op: 'chart', data: 'Sums', labels: 'Region', values: ['sum Units', 'count'], title: 'A' },
    ]);
    const sums = book.sheets.find(({ name }) => name === 'Sums')!;
    expect(sums.charts[0].series?.map(({ values }) => values)).toEqual([
      'Sums!B2:B4',
      'Sums!C2:C4',
    ]);
  });

  it('is a row put in before the total, which goes with the table', async () => {
    const budget = (): SheetsGiven => ({
      Budget: [
        ['Item', 'Plan', 'Actual', 'Left'],
        ['Rent', 1200, 1150, '=B2-C2'],
        ['Food', 400, 420, '=B3-C3'],
        ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)', '=SUM(D2:D3)'],
      ],
    });
    const rows = { op: 'insert', rows: '4:5', values: [['Insurance', 80, 80, '=B5-C5']] };
    const book = bookWith(budget());
    await change(book, [rows]);
    const now = [
      ['Food', 400, 420, '=B3-C3'],
      ['Insurance', 80, 80, '=B4-C4'],
      ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)'],
    ];
    expect(written(book, 'A3:D5')).toEqual(now);
    expect(shown(book, 'A6')).toEqual([[null]]);
    // As many rows as there are values for come in, and empty ones when there are none.
    const several = bookWith(budget());
    await change(several, [
      {
        op: 'insert',
        rows: '3:3',
        values: [
          ['Water', 1, 1],
          ['Power', 2, 2],
        ],
      },
      { op: 'insert', rows: '2:2', values: [['', '']] },
    ]);
    expect(shown(several, 'A1:A7').flat()).toEqual([
      ...['Item', null, 'Rent', 'Water', 'Power', 'Food', 'Total'],
    ]);
    // Within the table they have the formulas of the others, and the sums take in a new first row.
    const within = bookWith(budget());
    await change(within, [
      { op: 'insert', rows: '3:3', values: [['Water', 30, 25]] },
      { op: 'insert', rows: '2:2', values: [{ Item: 'Home', Plan: 5, Actual: 4 }] },
    ]);
    expect(written(within, 'A2:D6')).toEqual([
      ['Home', 5, 4, '=B2-C2'],
      ['Rent', 1200, 1150, '=B3-C3'],
      ['Water', 30, 25, '=B4-C4'],
      ['Food', 400, 420, '=B5-C5'],
      ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)'],
    ]);
    // The same when the table is a native one, whose total stands below it.
    const native = bookWith(budget());
    await change(native, [{ op: 'table', range: 'Budget', name: 'Budget' }]);
    await change(native, [rows]);
    expect(written(native, 'A3:D5')).toEqual(now);
    expect(native.info().sheets[0].tables).toEqual([{ name: 'Budget', range: 'A1:D4' }]);
  });
});

describe('rows of a table on a sheet of their own', () => {
  const orders = (): SheetsGiven => ({
    Orders: {
      cells: [
        ['No.', 'Date', 'Units', 'Price', 'Amount', 'State'],
        ['0012', 46030, 10, 4, '=C2*D2', 'Open'],
        ['0013', 46040, 5, 4, '=C3*D3', 'Paid'],
        ['0014', 46050, 8, 5, '=C4*D4', 'open'],
        ['0015', 46051, 1, 9, '=C5*D5', 'Open'],
        ['Total', null, '=SUM(C2:C5)', null, '=SUM(E2:E5)', null],
      ],
      formats: { 'B2:B5': 'yyyy-mm-dd', 'D2:E6': '$#,##0.00' },
    },
  });

  it('are those that meet a condition, with their formulas', async () => {
    const book = bookWith(orders());
    const { changes } = await change(book, [
      { op: 'copy', from: 'Orders', where: { column: 'State', is: 'Open' }, to: 'Open orders' },
    ]);
    expect(changes).toMatchObject([
      { kind: 'sheet', name: 'Open orders', area: { bottom: 4, right: 6 } },
    ]);
    expect(written(book, 'Open orders!A1:F4')).toEqual([
      ['No.', 'Date', 'Units', 'Price', 'Amount', 'State'],
      ['0012', 46030, 10, 4, '=C2*D2', 'Open'],
      ['0014', 46050, 8, 5, '=C3*D3', 'open'],
      ['0015', 46051, 1, 9, '=C4*D4', 'Open'],
    ]);
    expect(cellsOf(book, 'Open orders!B2:E2').formats).toEqual([
      { range: 'B2', code: 'yyyy-mm-dd' },
      { range: 'C2', code: 'General' },
      { range: 'D2:E2', code: '$#,##0.00' },
    ]);
  });

  it('can be the largest ones, and only some of their columns', async () => {
    const book = bookWith(orders());
    await change(book, [
      {
        ...{ op: 'copy', from: 'Orders', columns: ['No.', 'Amount'], sort: '-Amount', first: 2 },
        to: 'Top 2',
      },
    ]);
    // Without the cells it needs a formula is what it gave.
    expect(written(book, 'Top 2!A1:B3')).toEqual([
      ['No.', 'Amount'],
      ['0012', 40],
      ['0014', 40],
    ]);
    expect(
      await only(orders(), { op: 'copy', from: 'Orders', where: { column: 'State', is: 'x' } }),
    ).toContain('no row');
    expect(await only(orders(), { op: 'copy', from: 'Orders', to: 'orders' })).toContain('already');
  });
});

describe('tables that belong together', () => {
  const year = (...rows: Entry[][]): Entry[][] => [['Month', 'Revenue', 'Cost'], ...rows];
  const years = (): SheetsGiven => ({
    2024: {
      cells: year(['Jan', 100, 80], ['Feb', 110, 84], ['Mar', 118, 90]),
      formats: { 'B2:C4': '$#,##0' },
    },
    2025: { cells: year(['Jan', 150, 101], ['Feb', 152, 104]), formats: { 'B2:C4': '$#,##0' } },
    2026: year(['Feb', 179, 143], ['Apr', 168, 150]),
  });

  it('are summarized with a column for each of them', async () => {
    const book = bookWith(years());
    const { changes } = await change(book, [
      {
        op: 'summarize',
        from: ['2024', '2025', '2026'],
        by: 'Month',
        show: 'sum Revenue',
        to: 'Years',
      },
      { op: 'chart', type: 'line', data: 'Years', labels: 'Month', title: 'Revenue' },
    ]);
    expect(shown(book, 'Years!A1:D6')).toEqual([
      ['Month', '2024', '2025', '2026'],
      ...[
        ['Jan', 100, 150, 0],
        ['Feb', 110, 152, 179],
        ['Mar', 118, 0, 0],
        ['Apr', 0, 0, 168],
      ],
      ['Total', 328, 302, 347],
    ]);
    expect(written(book, 'Years!C3')).toEqual([["=SUMIFS('2025'!$B$2:$B$3,'2025'!$A$2:$A$3,$A3)"]]);
    expect(changes[0]).toMatchObject({
      kind: 'summary',
      show: ['2024', '2025', '2026'],
      groups: 4,
    });
    expect(book.sheets.find(({ name }) => name === 'Years')!.charts[0].series).toHaveLength(3);
    // They go on working, and look like what they are from.
    book.type('2025!B2', 160);
    expect(shown(book, 'Years!C2')).toEqual([[160]]);
    expect(cellsOf(book, 'Years!B2:C2').formats).toEqual([{ range: 'B2:C2', code: '$#,##0' }]);
  });

  it('are put side by side when each is asked for by itself', async () => {
    const book = bookWith(years());
    const one = (from: string) => ({
      ...{ op: 'summarize', from, by: 'Month', show: ['sum Revenue', 'average Cost'], to: 'Trend' },
    });
    await change(book, [
      ...[one('2024'), one('2025')],
      { op: 'chart', data: 'Trend', labels: 'Month', values: ['sum Revenue'], title: 'Trend' },
    ]);
    expect(shown(book, 'Trend!A1:E3')).toEqual([
      ['Month', 'Revenue 2024', 'Revenue 2025', 'Average Cost 2024', 'Average Cost 2025'],
      ...[
        ['Jan', 100, 150, 80, 101],
        ['Feb', 110, 152, 84, 104],
      ],
    ]);
    // Where there is no such month there is no average.
    expect(shown(book, 'Trend!A4:E4')).toEqual([['Mar', 118, 0, 90, null]]);
    const { series } = book.sheets.find(({ name }) => name === 'Trend')!.charts[0];
    expect(series!.map(({ values }) => values)).toEqual(['Trend!B2:B4', 'Trend!C2:C4']);
    // What can’t be put together is said, and nothing is left out without a word.
    const { refused } = await asked(bookWith(years()), [
      ...[one('2024'), { ...one('2025'), by: 'Cost' }],
    ]);
    expect(refused[0]).toContain('there is a sheet “Trend” already');
  });

  it('are put into one list, with where each row is from', async () => {
    const book = bookWith({
      North: {
        cells: [
          ['Item', 'Units', 'Price', 'Sum'],
          ['Tea', 2, 5, '=B2*C2'],
          ['Cups', 1, 9, '=B3*C3'],
        ],
        formats: { 'C2:D3': '$0.00' },
      },
      South: [
        ['Item', 'Price', 'Units', 'Note'],
        ['Pans', 30, 1, 'late'],
        ['Tea', 5, 4, null],
      ],
    });
    await change(book, [{ op: 'copy', from: ['North', 'South'], to: 'All' }]);
    expect(written(book, 'All!A1:F5')).toEqual([
      ['Source', 'Item', 'Units', 'Price', 'Sum', 'Note'],
      ['North', 'Tea', 2, 5, '=C2*D2', null],
      ['North', 'Cups', 1, 9, '=C3*D3', null],
      ['South', 'Pans', 1, 30, null, 'late'],
      ['South', 'Tea', 4, 5, null, null],
    ]);
    const tea = bookWith({
      一月: [
        ['品名', '数量'],
        ['茶', 1],
      ],
      二月: [
        ['品名', '数量'],
        ['茶', 3],
        ['杯', 2],
      ],
    });
    await change(tea, [
      { op: 'copy', from: '一月', to: '合并' },
      { op: 'copy', from: '二月', to: '合并', where: { column: '品名', is: '茶' } },
    ]);
    expect(shown(tea, '合并!A1:C3')).toEqual([
      ...[
        ['来源', '品名', '数量'],
        ['一月', '茶', 1],
        ['二月', '茶', 3],
      ],
    ]);
  });

  it('give each other what they have for the same thing', async () => {
    const shop = (): SheetsGiven => ({
      Orders: [
        ['No.', 'Item', 'Units', 'Price'],
        ['D1', 'Beans', 12, null],
        ['D2', 'Cups', 3, null],
      ],
      'Price list': {
        cells: [
          ['Name', 'Net'],
          ['Filters', 25],
          ['Beans', 88],
        ],
        formats: { 'B2:B3': '$0.00' },
      },
    });
    const book = bookWith(shop());
    await change(book, [
      {
        op: 'lookup',
        table: 'Orders',
        name: 'Price',
        from: 'Price list',
        by: { Item: 'Name' },
        take: 'Net',
        none: 'none',
      },
    ]);
    expect(written(book, 'D2:D3')).toEqual([
      ["=IFERROR(INDEX('Price list'!$B$2:$B$3,MATCH($B2,'Price list'!$A$2:$A$3,0)),\"none\")"],
      ["=IFERROR(INDEX('Price list'!$B$2:$B$3,MATCH($B3,'Price list'!$A$2:$A$3,0)),\"none\")"],
    ]);
    expect(shown(book, 'D2:D3')).toEqual([[88], ['none']]);
    expect(cellsOf(book, 'D2:D3').formats).toEqual([{ range: 'D2:D3', code: '$0.00' }]);
    // A column that isn’t there is made, and the key is what both tables have.
    const other = bookWith({
      Orders: [
        ['Item', 'Units'],
        ['Beans', 12],
      ],
      Stock: [
        ['Item', 'Left'],
        ['Beans', 40],
      ],
    });
    await change(other, [{ op: 'lookup', table: 'Orders', from: 'Stock', take: 'Left' }]);
    expect(shown(other, 'A1:C2')).toEqual([
      ['Item', 'Units', 'Left'],
      ['Beans', 12, 40],
    ]);
    // As a small model has called it.
    const own = bookWith(shop());
    await change(own, [
      {
        ...{ op: 'lookup', table: 'Orders', column: 'Price', lookup_table: 'Price list' },
        ...{ match_column: { Item: 'Name' }, lookup_column: 'Net' },
      },
    ]);
    expect(shown(own, 'D2:D3')).toEqual([[88], ['']]);
    const { refused } = await asked(bookWith(shop()), [
      { op: 'lookup', table: 'Orders', name: 'Price', from: 'Price list', take: 'Net' },
    ]);
    expect(refused[0]).toContain(
      'by has to say what both have. Orders!A1:D3 has No., Item, Units, Price',
    );
  });
});

describe('what needs no change', () => {
  const nothing = async (sheets: SheetsGiven, ...operations: unknown[]) => {
    const { changes, refused, needless } = await asked(bookWith(sheets), operations);
    expect([changes, refused]).toEqual([[], []]);
    return needless.join('\n');
  };
  it('is told apart from what can’t be done', async () => {
    const tidy = {
      S: [
        ['Name', 'Units'],
        ['a', 1],
        ['b', 2],
        ['c', 3],
      ],
    };
    expect(await nothing(tidy, { op: 'clean', range: 'S' })).toContain('S!A1:B4');
    expect(await nothing(tidy, { op: 'dedupe', table: 'S' })).toContain('twice');
    expect(await nothing(tidy, { op: 'delete', rows: 'empty' })).toContain('no empty row');
    expect(await nothing(sales(), { op: 'set', range: 'D2:D4', formula: '=B2*C2' })).toContain(
      'has that already',
    );
    expect(await nothing(sales(), { op: 'set', range: 'A2:B2', values: ['North', 10] })).toContain(
      'has that already',
    );
    expect(await nothing(sales(), { op: 'view', filter: false })).toContain('no filter');
    expect(await nothing(sales(), { op: 'rename', sheet: 'Sales', name: 'Sales' })).toContain(
      'name already',
    );
    const native = bookWith(tidy);
    await change(native, [{ op: 'table', range: 'S', name: 'T' }]);
    expect((await asked(native, [{ op: 'table', range: 'S' }])).needless[0]).toContain('already');
  });
});

describe('totals', () => {
  const orders = (more: Entry[][] = []): SheetsGiven => ({
    Orders: {
      cells: [
        ['No.', 'Region', 'Units', 'Price', 'Revenue', 'Cost', 'Margin', 'Date'],
        [1, 'North', 10, 4, '=C2*D2', 30, '=(E2-F2)/E2', 46030],
        [2, 'South', 5, 4, '=C3*D3', 15, '=(E3-F3)/E3', 46040],
        [3, 'East', 8, 5, '=C4*D4', 20, '=(E4-F4)/E4', 46050],
        ...more,
      ],
      formats: { 'D2:F4': '$#,##0.00', 'G2:G4': '0.0%', 'H2:H4': 'yyyy-mm-dd' },
    },
  });

  it('go below a table, for the columns that add up, and rates are worked out from them', async () => {
    const book = bookWith(orders());
    const { changes } = await change(book, [{ op: 'total', table: 'Orders' }]);
    expect(changes).toMatchObject([{ kind: 'total', of: ['Units', 'Revenue', 'Cost', 'Margin'] }]);
    expect(written(book, 'A5:H5')).toEqual([
      // No sum of numbers that only count the rows, of prices or of dates.
      ['Total', null, '=SUM(C2:C4)', null, '=SUM(E2:E4)', '=SUM(F2:F4)', '=(E5-F5)/E5', null],
    ]);
    expect(shown(book, 'G5')).toEqual([[35 / 100]]);
    expect(cellsOf(book, 'E5:G5').formats).toEqual([
      { range: 'E5:F5', code: '$#,##0.00' },
      { range: 'G5', code: '0.0%' },
    ]);
    const [{ blocks }] = book.carryOut([
      { do: 'looks', sheet: 'Orders', range: 'A5:H5', keys: ['bold', 'lines'] },
    ]);
    expect(blocks).toEqual([
      { range: 'A5:H5', look: { bold: true, lines: { top: 'thin #7F8AA3' } } },
    ]);
  });

  it('are what is asked for, in the words of the table', async () => {
    const sheets = {
      销售: [
        ['地区', '数量', '单价'],
        ['华东', 10, 4],
        ['华南', 5, 6],
      ],
    };
    const book = bookWith(sheets);
    await change(book, [{ op: 'total', table: '销售', show: ['数量', 'average 单价'] }]);
    expect(written(book, 'A4:C4')).toEqual([['合计', '=SUM(B2:B3)', '=AVERAGE(C2:C3)']]);
    // Two figures of one column are two rows.
    const other = bookWith(sheets);
    await change(other, [
      { op: 'total', show: ['sum 数量', 'average 数量', 'max 单价'], label: '总计' },
    ]);
    expect(written(other, 'A4:C6')).toEqual([
      ['总计', '=SUM(B2:B3)', null],
      ['平均', '=AVERAGE(B2:B3)', null],
      ['最大值', null, '=MAX(C2:C3)'],
    ]);
    // A count in the first column leaves no room for a name before the figures.
    const third = bookWith(sheets);
    await change(third, [{ op: 'total', show: ['count 地区', 'sum 数量'] }]);
    expect(written(third, 'A4:C4')).toEqual([['=COUNTA(A2:A3)', '=SUM(B2:B3)', null]]);
  });

  it('of another kind go below those that are there', async () => {
    const book = bookWith(orders([['Total', null, '=SUM(C2:C4)', null, '=SUM(E2:E4)']]));
    await change(book, [{ op: 'total', show: ['average Units', 'average Price'] }]);
    await change(book, [
      { op: 'append', table: 'Orders', rows: [['Highest', null, '=MAX(C2:C4)']] },
    ]);
    expect(written(book, 'A5:E7')).toEqual([
      ['Total', null, '=SUM(C2:C4)', null, '=SUM(E2:E4)'],
      ['Average', null, '=AVERAGE(C2:C4)', '=AVERAGE(D2:D4)', null],
      ['Highest', null, '=MAX(C2:C4)', null, null],
    ]);
    // They stay below when the table is sorted, and grow with it.
    await change(book, [
      { op: 'sort', by: [{ column: 'Units' }] },
      { op: 'append', table: 'Orders', rows: [{ Region: 'West', Units: 1, Price: 2 }] },
      { op: 'column', name: 'Profit', formula: '=E2-F2' },
    ]);
    expect(written(book, 'A5:E8')).toEqual([
      [1, 'North', 10, 4, '=C5*D5'],
      ['Total', null, '=SUM(C2:C5)', null, '=SUM(E2:E5)'],
      ['Average', null, '=AVERAGE(C2:C5)', '=AVERAGE(D2:D5)', null],
      ['Highest', null, '=MAX(C2:C5)', null, null],
    ]);
    // A new column has the figures that the ones it is made of have.
    expect(written(book, 'I6:I8')).toEqual([['=SUM(I2:I5)'], [null], [null]]);
  });

  it('make room where something stands below, and keep a row free', async () => {
    const book = bookWith(orders([[], ['Note', 'prices are net']]));
    await change(book, [{ op: 'total', table: 'Orders!A1:H4', show: 'sum Units' }]);
    expect(written(book, 'A4:C7')).toEqual([
      [3, 'East', 8],
      ['Total', null, '=SUM(C2:C4)'],
      [null, null, null],
      ['Note', 'prices are net', null],
    ]);
  });

  it('fill in what a total row lacks, and say when there is nothing to add', async () => {
    const book = bookWith(orders([['Total', null, '=SUM(C2:C4)', null, null, '=SUM(F2:F4)']]));
    const { changes } = await change(book, [{ op: 'total', table: 'Orders' }]);
    expect(changes).toMatchObject([{ kind: 'total', of: ['Revenue', 'Margin'] }]);
    // One that names its column in a way that doesn't move along is no pattern for others.
    const fixed = bookWith(orders([['Total', null, '=SUM($C$2:$C$4)']]));
    await change(fixed, [{ op: 'total', table: 'Orders', show: 'sum Cost' }]);
    expect(written(fixed, 'F5')).toEqual([['=SUM(F2:F4)']]);
    expect(written(book, 'A5:G6')).toEqual([
      ['Total', null, '=SUM(C2:C4)', null, '=SUM(E2:E4)', '=SUM(F2:F4)', '=(E5-F5)/E5'],
      [null, null, null, null, null, null, null],
    ]);
    const again = await asked(book, [{ op: 'total', table: 'Orders' }]);
    expect(again.needless[0]).toContain('has its totals already, in row 5');
    expect(await only({ T: [['Name'], ['a'], ['b'], ['c']] }, { op: 'total' })).toContain(
      'no column',
    );
    expect(await only(orders(), { op: 'total', show: ['sum Profit'] })).toContain('Profit');
    expect(await only(orders(), { op: 'total', show: ['distinct Region'] })).toContain('sum');
  });

  it('are known when they come as a row or as cells', async () => {
    const book = bookWith(orders());
    await change(book, [
      {
        op: 'append',
        table: 'Orders',
        // A figure that was worked out in the head is a formula all the same.
        rows: [['Total', null, 23, null, '=SUM(E2:E4)']],
      },
    ]);
    expect(written(book, 'A5:H5')).toEqual([
      ['Total', null, '=SUM(C2:C4)', null, '=SUM(E2:E4)', null, null, null],
    ]);
    // A sum stands below what it adds up, wherever a model that counts badly has put it.
    const shifted = bookWith(orders());
    await change(shifted, [
      {
        ...{ op: 'set', range: 'A5:H5' },
        values: [['Total', null, null, '=SUM(E2:E5)', '=SUM(F2:F5)', 0, null, null]],
      },
    ]);
    expect(written(shifted, 'A5:H5')).toEqual([
      ['Total', null, null, null, '=SUM(E2:E4)', '=SUM(F2:F4)', null, null],
    ]);
    const other = bookWith({ ...orders(), Sum: [['All', '=SUM(Orders!C2:C4)']] });
    const { changes } = await change(other, [
      { op: 'set', range: 'A5:C5', values: [['Total', '', '=SUM(C2:C4)']] },
    ]);
    expect(changes).toMatchObject([{ kind: 'total', of: ['Units'] }]);
    // Nothing that adds the rows up counts their total as well.
    expect(written(other, 'Sum!B1')).toEqual([['=SUM(Orders!C2:C4)']]);
    expect(
      await only(orders([['Total', null, '=SUM(C2:C4)']]), {
        ...{ op: 'append', table: 'Orders' },
        rows: [['Total', null, 1]],
      }),
    ).toContain('total row already');
    expect(
      await only(orders(), {
        ...{ op: 'append', table: 'Orders' },
        rows: [
          [4, 'West', 1, 1],
          ['Total', null, 24],
        ],
      }),
    ).toContain('{"op":"total"}');
  });

  it('are not counted twice by formulas that take whole columns', async () => {
    const sheets = {
      ...orders(),
      Sum: [
        ['All', '=SUM(Orders!C:C)'],
        ['North', '=SUMIFS(Orders!C:C,Orders!B:B,"North")'],
      ],
    };
    const why = await only(sheets, { op: 'total', table: 'Orders' });
    expect(why).toContain('Sum!B1 =SUM(Orders!C:C)');
    expect(why).toContain('Orders!C2:C4');
    expect(why).not.toContain('SUMIFS');
    const book = bookWith(sheets);
    await change(book, [
      { op: 'set', range: 'Sum!B1', formula: '=SUM(Orders!C2:C4)' },
      { op: 'total', table: 'Orders' },
    ]);
    expect(shown(book, 'Sum!B1')).toEqual([[23]]);
  });

  it('that stand below a native table are its own', async () => {
    const sheets = orders([['Total', null, '=SUM(C2:C4)', null, '=SUM(E2:E4)']]);
    const book = bookWith(sheets);
    await change(book, [{ op: 'table', range: 'Orders', name: 'Orders' }]);
    // The table ends above them.
    expect(book.info().sheets[0].tables).toEqual([{ name: 'Orders', range: 'A1:H4' }]);
    await change(book, [
      { op: 'column', table: 'Orders', name: 'Profit', formula: '=[Revenue]-[Cost]' },
      { op: 'append', table: 'Orders', rows: [{ 'No.': 4, Units: 1, Price: 9 }] },
      { op: 'total', table: 'Orders', show: ['sum Cost'] },
    ]);
    expect(book.info().sheets[0].tables).toEqual([{ name: 'Orders', range: 'A1:I5' }]);
    expect(written(book, 'A6:I6')).toEqual([
      ['Total', null, '=SUM(C2:C5)', null, '=SUM(E2:E5)', '=SUM(F2:F5)', null, null, null].map(
        (entry, i) => (i === 8 ? '=SUM(I2:I5)' : entry),
      ),
    ]);
    const { changes } = await asked(book, [{ op: 'view', sheet: 'Orders', filter: true }]);
    expect(changes).toMatchObject([{ kind: 'view', filter: { top: 1, bottom: 5 } }]);
  });

  it('are the total row of a native table, which stays one', async () => {
    const book = bookWith(orders([[], ['Note']]));
    await change(book, [{ op: 'table', range: 'Orders!A1:H4', name: 'Orders' }]);
    const { changes } = await change(book, [{ op: 'total', table: 'Orders' }]);
    // Excel makes the room for it.
    expect(changes.map(({ kind }) => kind)).toEqual(['total']);
    expect(changeLines(changes)).toMatchObject([
      { ids: ['c1'], text: 'Orders!A5:H5：合计行（Units、Revenue、Cost、Margin）' },
    ]);
    expect(written(book, 'A4:H7')).toEqual([
      [3, 'East', 8, 5, '=C4*D4', 20, '=(E4-F4)/E4', 46050],
      ...[['Total', null, '=SUBTOTAL(109,C2:C4)', null, '=SUBTOTAL(109,E2:E4)']].map((row) => [
        ...row,
        ...['=SUBTOTAL(109,F2:F4)', '=(E5-F5)/E5', null],
      ]),
      [null, null, null, null, null, null, null, null],
      ['Note', null, null, null, null, null, null, null],
    ]);
    expect(book.info().sheets[0].tables).toEqual([
      { name: 'Orders', range: 'A1:H5', totals: true },
    ]);
    const two = await asked(bookWith(orders()), [
      { op: 'table', range: 'Orders', name: 'Orders' },
      { op: 'view', filter: true },
    ]);
    expect(two.refused).toEqual([]);
    const native = bookWith(orders());
    await change(native, [{ op: 'table', range: 'Orders', name: 'Orders' }]);
    const { refused } = await asked(native, [
      { op: 'total', show: ['sum Units', 'average Units'] },
    ]);
    expect(refused[0]).toContain('one total row');
  });

  it('of a new column are worked out like its rows where it divides, and are none for prices', async () => {
    const book = bookWith(orders());
    await change(book, [{ op: 'total', table: 'Orders' }]);
    await change(book, [
      { op: 'column', name: 'Average', formula: '=[Revenue]/[Units]', format: 'currency' },
      { op: 'column', name: 'Per person', formula: '=[Revenue]/[Price]' },
      { op: 'column', name: 'Net', formula: '=[Revenue]/1.19', format: 'currency' },
      { op: 'column', name: 'Unit cost', values: [3, 3, 2.5] },
      { op: 'column', name: 'Bonus', values: [1, 2, 3] },
    ]);
    expect(written(book, 'I5:M5')).toEqual([
      // What isn’t summed itself gives no average, and a part of an amount is one.
      ['=E5/C5', null, '=SUM(K2:K4)', null, '=SUM(M2:M4)'],
    ]);
    expect(shown(book, 'I5')[0][0]).toBeCloseTo(100 / 23);
    // Beside a sum and an average it has the figure of the column it is made of.
    const mixed = bookWith(
      orders([['Total', null, '=SUM(C2:C4)', '=AVERAGE(D2:D4)', '=SUM(E2:E4)']]),
    );
    await change(mixed, [
      { op: 'column', name: 'With tax', formula: '=[Price]*1.19' },
      { op: 'column', name: 'Again', formula: '=[Units]*[Price]' },
      { op: 'column', name: 'Ratio', formula: '=[Revenue]/[Price]' },
    ]);
    expect(written(mixed, 'I5:K5')).toEqual([['=AVERAGE(I2:I4)', '=SUM(J2:J4)', '=SUM(K2:K4)']]);
    // The largest and the average can be told of any figures.
    const most = bookWith(orders());
    await change(most, [{ op: 'total', show: ['sum Revenue', 'max Revenue', 'average Revenue'] }]);
    await change(most, [
      { op: 'column', name: 'Share', formula: '=[Cost]/[Revenue]', format: 'percent' },
      { op: 'column', name: 'Unit price', formula: '=[Revenue]/[Units]' },
    ]);
    expect(written(most, 'I5:J7')).toEqual([
      [null, null],
      ['=MAX(I2:I4)', '=MAX(J2:J4)'],
      ['=AVERAGE(I2:I4)', '=AVERAGE(J2:J4)'],
    ]);
  });

  it('take in a column that is new, and go on when rows are added', async () => {
    const book = bookWith(orders());
    await change(book, [
      { op: 'total', table: 'Orders', show: ['sum Units', 'sum Profit'] },
      { op: 'column', table: 'Orders', name: 'Profit', formula: '=E2-F2' },
      { op: 'append', table: 'Orders', rows: [{ 'No.': 4, Region: 'West', Units: 1, Price: 9 }] },
    ]);
    expect(written(book, 'A6:I6')).toEqual([
      ['Total', null, '=SUM(C2:C5)', null, null, null, null, null, '=SUM(I2:I5)'],
    ]);
    await change(book, [
      { op: 'append', table: 'Orders', rows: [{ 'No.': 5, Region: 'West', Units: 2, Price: 9 }] },
    ]);
    expect(written(book, 'C7')).toEqual([['=SUM(C2:C6)']]);
  });
});

describe('contents', () => {
  const messy = (): SheetsGiven => ({
    Orders: {
      cells: [
        ['Date', 'Region', 'Amount', 'Code'],
        ['2026/3/5', ' north', '1,200', '007'],
        ['3/14/2026', 'North', 300, '012'],
        ['2026-03-20', 'NORTH ', '$45.50', '013'],
        [46100, 'South', 12, '100'],
      ],
      formats: { A5: 'm/d/yyyy' },
    },
  });
  it('are tidied where they look wrong, and codes stay', async () => {
    const book = bookWith(messy());
    const { changes } = await change(book, [{ op: 'clean', range: 'Orders' }]);
    expect(shown(book, 'A2:D5')).toEqual([
      [46086, 'North', 1200, '007'],
      [46095, 'North', 300, '012'],
      [46101, 'North', 45.5, '013'],
      [46100, 'South', 12, '100'],
    ]);
    expect(changes[0]).toMatchObject({ kind: 'clean', unclear: [] });
    expect(cellsOf(book, 'A2:A5').formats).toHaveLength(1);
  });
  it('get one spelling, one case or one format when that is asked', async () => {
    const book = bookWith(messy());
    await change(book, [
      { op: 'clean', range: 'B:B', map: { north: 'N', South: 'S' } },
      { op: 'clean', range: 'A2:A5', do: ['date'], format: 'yyyy-mm-dd' },
    ]);
    expect(shown(book, 'B2:B5')).toEqual([['N'], ['N'], ['N'], ['S']]);
    expect(cellsOf(book, 'A2:A5').formats).toEqual([{ range: 'A2:A5', code: 'yyyy-mm-dd' }]);
    const { needless } = await asked(bookWith(sales()), [{ op: 'clean', range: 'Sales' }]);
    expect(needless[0]).toContain('nothing to tidy');
  });
  it('fill what is empty, with one value or with what stands above', async () => {
    const list = (): SheetsGiven => ({
      S: [
        ['Region', 'Shop', 'Units'],
        ['North', 'a', 1],
        [null, 'b', null],
        ['South', 'c', 3],
        [null, 'd', null],
      ],
    });
    const book = bookWith(list());
    const { changes } = await change(book, [
      { op: 'clean', range: 'S!Region', empty: 'above' },
      // What there is no such thing as is left out where the rest is known.
      { op: 'clean', range: 'S!Units', do: ['spaces', 'fill'], empty: 0 },
    ]);
    expect(changes).toMatchObject([{ kind: 'clean' }, { kind: 'clean' }]);
    expect(shown(book, 'A2:C5')).toEqual([
      ['North', 'a', 1],
      ['North', 'b', 0],
      ['South', 'c', 3],
      ['South', 'd', 0],
    ]);
    expect(await only(list(), { op: 'clean', range: 'S', do: ['fill'] })).toContain('do can be');
    expect(await only(list(), { op: 'set', range: 'A2:A5', values: ['x'] })).toContain('"value"');
  });
  it('are left alone in columns of a table where nothing of the kind is wrong', async () => {
    const book = bookWith({
      Stock: [
        ['Code', 'Item', 'State', 'Units'],
        ['007', 'USB cable', 'open', '12'],
        ['008', 'McDonald tray', 'Open', 5],
        ['009', 'iPad stand', 'Open', 7],
        ['010', 'Lid', 'closed', 9],
      ],
    });
    const { changes } = await change(book, [
      { op: 'clean', range: 'Stock', do: ['spaces', 'title', 'number', 'date'] },
    ]);
    expect(changes[0]).toMatchObject({ kind: 'clean' });
    expect(shown(book, 'A2:D5')).toEqual([
      ['007', 'USB cable', 'Open', 12],
      ['008', 'McDonald tray', 'Open', 5],
      ['009', 'iPad stand', 'Open', 7],
      ['010', 'Lid', 'Closed', 9],
    ]);
    // One column is taken at its word.
    await change(book, [{ op: 'clean', range: 'B2:B5', do: ['title'] }]);
    expect(shown(book, 'B2:B3').flat()).toEqual(['USB Cable', 'McDonald Tray']);
  });
  it('ask which is the day, when nothing tells', async () => {
    const book = bookWith({
      D: [
        ['Due', 'x'],
        ['3/5/2026', 1],
        ['4/6/2026', 2],
      ],
    });
    const { refused } = await asked(book, [{ op: 'clean', range: 'D', do: ['date'] }]);
    expect(refused.join()).toContain('day or the month first');
  });
  it('get other words, and other amounts', async () => {
    const book = bookWith({
      Prices: [
        ['Item', 'Price', 'Rate', 'With tax'],
        ['Old box', 19.99, 0.035, '=B2*1.1'],
        ['old lid', 100, 0.04, '=B3*1.1'],
      ],
      More: [['An old one']],
    });
    await change(book, [
      { op: 'replace', find: 'old', with: 'New', range: 'all' },
      { op: 'compute', range: 'B2:B3', times: 1.05 },
      { op: 'compute', range: 'C2:C3', times: 1.05 },
    ]);
    expect(written(book, 'Prices!A2:D3')).toEqual([
      ['New box', 20.99, 0.03675, '=B2*1.1'],
      ['New lid', 105, 0.042, '=B3*1.1'],
    ]);
    expect(shown(book, 'More!A1')).toEqual([['An New one']]);
    expect(await only(sales(), { op: 'compute', range: 'D2:D4', times: 2 })).toContain('formulas');
    expect(await only(sales(), { op: 'replace', find: 'West', with: 'x' })).toContain('isn’t in');
    expect(
      await only(sales(), { op: 'replace', range: 'A2:A4', find: 'th', with: 'x', whole: true }),
    ).toContain('no cell has only “th” in it, but 2 have it in their text, such as A2 “North”');
  });
});

describe('what this Excel does otherwise', () => {
  /** A workbook in an Excel with some peculiarities. */
  const onChineseMac = (sheets: SheetsGiven) => {
    const book = bookWith(sheets);
    const { overview } = book;
    book.overview = async () => ({ ...(await overview()), currency: '¥', wholeSizes: true });
    return book;
  };
  const prices = (): SheetsGiven => ({
    S: [
      ['Item', 'Price'],
      ['a', '$1,200'],
      ['b', '$30'],
    ],
  });
  const codes = (book: ReturnType<typeof bookWith>, range: string) =>
    cellsOf(book, range).formats.map(({ code }) => code);

  it('shows dollars as dollars where it would take $ for its own currency', async () => {
    const book = onChineseMac(prices());
    await change(book, [{ op: 'clean', range: 'S!B2:B3', do: ['number'] }]);
    expect(codes(book, 'B2:B3')).toEqual(['[$$-409]#,##0']);
    await change(book, [{ op: 'format', range: 'S!B2:B3', number: '$#,##0.00' }]);
    expect(codes(book, 'B2:B3')).toEqual(['[$$-409]#,##0.00']);
    await change(book, [{ op: 'format', range: 'S!B2:B3', number: '¥#,##0.00' }]);
    expect(codes(book, 'B2:B3')).toEqual(['¥#,##0.00']);
    // Elsewhere it is what it says.
    const other = bookWith(prices());
    await change(other, [{ op: 'format', range: 'S!B2:B3', number: '$#,##0.00' }]);
    expect(codes(other, 'B2:B3')).toEqual(['$#,##0.00']);
  });

  it('loses the total of a native table that is written together with its rows', async () => {
    const book = bookWith({
      S: [
        ['Item', 'Units'],
        ['a', 1],
        ['b', 3],
      ],
    });
    await change(book, [{ op: 'table', range: 'S', name: 'T' }]);
    await change(book, [{ op: 'total', table: 'T' }]);
    const { changes } = await change(book, [
      { op: 'column', table: 'T', name: 'Share', formula: '=[Units]/SUM(T[Units])' },
      { op: 'column', table: 'T', name: 'Twice', before: 'Units', formula: '=[Units]*2' },
      {
        op: 'append',
        table: 'T',
        rows: [
          ['c', null, 5],
          ['d', null, 6],
        ],
      },
    ]);
    const writes = changes.map(({ steps }) =>
      steps.flatMap((step) => (step.do === 'write' ? [step.range] : [])),
    );
    expect(writes.slice(0, 2)).toEqual([
      ['C1', 'C1:C3', 'C4'],
      ['B1:B3', 'B4'],
    ]);
    // New rows stand above the total row, which has moved down.
    expect(writes[2][0]).toBe('A4:D5');
    expect(written(book, 'A6:D6')).toEqual([
      ['Total', '=SUBTOTAL(109,B2:B5)', '=SUBTOTAL(109,C2:C5)', '=SUBTOTAL(109,D2:D5)'],
    ]);
  });

  it('gets font sizes it can have', async () => {
    const book = onChineseMac(prices());
    const { changes } = await change(book, [{ op: 'format', range: 'S!A1:B1', size: 10.5 }]);
    expect(changes).toMatchObject([{ look: { size: 11 } }]);
    const [{ blocks }] = book.carryOut([
      { do: 'looks', sheet: 'S', range: 'A1:B1', keys: ['size'] },
    ]);
    expect(blocks).toEqual([{ range: 'A1:B1', look: { size: 11 } }]);
  });
});

describe('looks', () => {
  it('take a number for so many decimals, and a format alone is one', async () => {
    const book = bookWith({
      S: {
        cells: [
          ['Share', 'Price', 'Plain'],
          [0.256, 1200, 5],
        ],
        formats: { A2: '0%', B2: '$#,##0.00' },
      },
    });
    const { changes } = await change(book, [
      { op: 'format', range: 'S!Share', number: 1 },
      { op: 'format', range: 'S!Price', number: 0 },
      { op: 'format', range: 'S!Plain', number: 2 },
      { op: 'set', range: 'A1:C1', values: null, format: 'text' },
    ]);
    expect(cellsOf(book, 'A2:C2').formats.map(({ code }) => code)).toEqual([
      ...['0.0%', '$#,##0', '0.00'],
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['format', 'format', 'format', 'format']);
  });

  it('are given to ranges, by rule, or taken from others', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'format', range: 'A1:D1', bold: true, fill: '#E9EEF8', align: 'center' },
      { op: 'format', range: 'C2:D5', number: 'currency', width: 'auto' },
      { op: 'format', range: 'A5:D5', like: 'A1:D1' },
      { op: 'highlight', range: 'D1:D4', when: '< 25', color: 'red' },
      { op: 'highlight', range: 'A2:D4', when: '=$B2>8', fill: '#FFF2CC' },
      { op: 'options', range: 'A2:A4', list: ['North', 'South', 'East'] },
      { op: 'view', freeze: true, filter: true },
    ]);
    const look = (range: string) =>
      book.carryOut([{ do: 'looks', sheet: 'Sales', range, keys: ['bold', 'fill', 'number'] }])[0]
        .blocks;
    expect(look('A1:D1')).toEqual([
      { range: 'A1:D1', look: { bold: true, fill: '#E9EEF8', number: 'General' } },
    ]);
    expect(look('A5:D5')).toEqual([
      { range: 'A5:D5', look: { bold: true, fill: '#E9EEF8', number: 'General' } },
    ]);
    expect(book.sheets[0].rules).toMatchObject([
      { range: 'D2:D4', rule: { when: { is: 'below', value: 25 }, color: '#C00000' } },
      { range: 'A2:D4', rule: { when: { is: 'formula', formula: '=$B2>8' }, fill: '#FFF2CC' } },
    ]);
    expect(book.sheets[0].options).toMatchObject([{ range: 'A2:A4' }]);
    const rules = async (when: string, range = 'B2:D4') =>
      (await asked(bookWith(sales()), [{ op: 'highlight', range, when }])).changes.map(
        (one) => one.kind === 'highlight' && one.rule.when,
      );
    // With the names of columns the whole row can be colored.
    expect(await rules('=[Units]>8')).toEqual([{ is: 'formula', formula: '=$B2>8' }]);
    expect(await rules('< 70%')).toEqual([{ is: 'below', value: 0.7 }]);
    expect(await rules('>= 2026-03-01', 'B2:B4')).toEqual([{ is: 'at least', value: 46082 }]);
    expect(await rules('between 10% and 20%')).toEqual([{ is: 'between', from: 0.1, to: 0.2 }]);
    expect(await rules('between 2026-01-01 and 2026-01-31', 'B2:B4')).toEqual([
      { is: 'between', from: 46023, to: 46053 },
    ]);
    expect(await rules('= Paid')).toEqual([{ is: 'equal', value: 'Paid' }]);
    // A formula without its sign, or with a column where a cell of it is meant.
    const north = [{ is: 'formula', formula: '=$A2="North"' }];
    for (const when of [
      ...['A2 = "North"', '[Region] = "North"', 'Region = North', 'Region == "North"'],
      '=[A2:A4]="North"',
    ])
      expect(await rules(when)).toEqual(north);
    // Held against its own neighbor, each cell has another one.
    expect(await rules('=B2>A2')).toEqual([{ is: 'formula', formula: '=B2>A2' }]);
    expect(await rules('=A2="North"', 'A2:A4')).toEqual([
      { is: 'formula', formula: '=A2="North"' },
    ]);
    expect(await rules('Units >= 10%')).toEqual([{ is: 'formula', formula: '=$B2>=0.1' }]);
    // A date is held against the dates, and colors their rows. Everything else is less than one.
    const orders = {
      S: { cells: [['No.', 'Date', 'Units'], ...[1, 2, 3].map((i) => [i, 46022 + i * 20, 5])] },
    };
    const early = (range: string) =>
      asked(bookWith({ S: { ...orders.S, formats: { 'B2:B4': 'yyyy-mm-dd' } } }), [
        { op: 'highlight', range, when: '< 2026-02-01', fill: 'red' },
      ]);
    for (const [range, area, rule] of [
      ['S', { left: 1, right: 3 }, { is: 'formula', formula: '=$B2<DATE(2026,2,1)' }],
      ['S!Date', { left: 2, right: 2 }, { is: 'below', value: 46054 }],
    ] as [string, object, object][])
      expect((await early(range)).changes).toMatchObject([{ area, rule: { when: rule } }]);
    // Without a date there is none to go by, and an empty one is not before any.
    const none = [{ op: 'highlight', range: 'S', when: 'between 2026-01-01 and 2026-02-01' }];
    expect((await asked(bookWith({ S: orders.S }), none)).refused[0]).toContain(
      'no column of S!A2:C4 has dates',
    );
    const open = { ...orders.S, cells: [...orders.S.cells, [4, null, 5]] };
    const { changes: gaps } = await asked(
      bookWith({ S: { ...open, formats: { 'B2:B4': 'yyyy-mm-dd' } } }),
      none,
    );
    expect(gaps).toMatchObject([
      {
        rule: {
          when: {
            formula: '=AND($B2<>"",$B2>=DATE(2026,1,1),$B2<=DATE(2026,2,1))',
          },
        },
      },
    ]);
    // The name of a column stands for its cells, and is nothing to choose itself.
    const named = await asked(book, [{ op: 'options', range: 'A1', list: ['x'] }]);
    expect(named.changes).toMatchObject([{ area: { top: 2, bottom: 4, left: 1, right: 1 } }]);
    const below = await asked(book, [{ op: 'options', range: 'A:A', list: ['x'] }]);
    expect(below.changes).toMatchObject([{ kind: 'options', area: { top: 2, left: 1, right: 1 } }]);
    expect(book.sheets[0].frozen).toEqual({ rows: 1, columns: 0 });
    expect(book.sheets[0].filter?.range).toBe('A1:D4');
    expect(changes).toHaveLength(7);
    const colors = await asked(bookWith(sales()), [
      { op: 'format', range: 'A1', fill: 'light green', color: 'darkblue' },
      { op: 'format', range: 'A2', fill: '浅红色', color: 'rgb(0, 128, 0)' },
    ]);
    expect(colors.changes).toMatchObject([
      { look: { fill: '#E2EFDA', color: '#1F2A44' } },
      { look: { fill: '#FBE3E3', color: '#008000' } },
    ]);
    // A rule that colors nothing may be about the wrong column.
    const wrong = {
      S: [
        ['Month', 'Cost', 'Profit'],
        ['Jan', 5, 9],
        ['Feb', 7, -2],
        ['Mar', 6, 1],
      ],
    };
    const aside = await asked(bookWith(wrong), [
      { op: 'highlight', range: 'S!B2:B4', when: '< 0' },
    ]);
    expect(aside.changes).toMatchObject([
      { kind: 'highlight', none: 'no cell of S!B2:B4 is like that now, and C3 is' },
    ]);
    const right = await asked(bookWith(wrong), [
      { op: 'highlight', range: 'S!B2:B4', when: '> 90' },
    ]);
    expect(right.changes[0]).not.toHaveProperty('none');
    expect(await only(sales(), { op: 'format', range: 'A1' })).toContain('how the cells');
    // A share of 25% isn't 0.3.
    const shares = {
      S: {
        cells: [
          ['Part', 'Share'],
          ['a', 0.25],
          ['b', 0.75],
          ['c', null],
        ],
        formats: { 'B2:B4': '0%' },
      },
    };
    const why = await only(shares, { op: 'format', range: 'B2:B4', number: '#,##0.0' });
    expect(why).toContain('"0.0%"');
    expect(why).toContain('"general"');
    const plain = await asked(bookWith(shares), [
      { op: 'format', range: 'B2:B4', number: '0.0%' },
      { op: 'format', range: 'B2:B4', number: 'general' },
      { op: 'format', range: 'A2:B4', number: 'number' },
    ]);
    expect(plain.changes).toHaveLength(3);
    expect(await only(sales(), { op: 'highlight', range: 'A1', when: 'pretty' })).toContain('when');
    // The looks of a name are none for the values under it.
    const plainly = bookWith(sales());
    await change(plainly, [
      { op: 'format', range: 'B1', bold: true },
      { op: 'format', range: 'B2:B4', number: '#,##0', like: 'B1' },
    ]);
    const [{ blocks: bold = [] }] = plainly.carryOut([
      { do: 'looks', sheet: 'Sales', range: 'B1:B4', keys: ['bold'] },
    ]);
    expect(bold.filter(({ look }) => look.bold).map(({ range }) => range)).toEqual(['B1']);
    expect(await only(sales(), { op: 'format', range: 'B2:B4', like: 'B1' })).toContain(
      'Sales!B1 is the name of the column',
    );
    // Dates are no amounts: another column is meant.
    const dated: SheetsGiven = {
      S: {
        cells: [
          ['Day', 'Amount'],
          [46030, 5],
          [46031, 1200],
        ],
        formats: { 'A2:A3': 'yyyy-mm-dd' },
      },
    };
    expect(await only(dated, { op: 'format', range: 'A2:A3', number: '#,##0.00' })).toContain(
      'S!A2:A3 (Day) has dates, and #,##0.00 would show 2026-01-08 as a plain number. Call the column that is meant by its name, such as S!Amount',
    );
    const signed = bookWith(dated);
    await change(signed, [
      { op: 'format', range: 'A2:A3', number: 'd mmm yyyy' },
      { op: 'format', range: 'S!Amount', number: '#,##0.00', currency: '¥' },
    ]);
    expect(cellsOf(signed, 'B2:B3').formats).toEqual([{ range: 'B2:B3', code: '¥#,##0.00' }]);
  });

  it('come with a native table, which its total stays out of', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'table', range: 'Sales', name: 'Sales 2026' }]);
    expect(book.info().sheets[0].tables).toEqual([{ name: 'Sales_2026', range: 'A1:D4' }]);
    expect((await asked(book, [{ op: 'table', range: 'Sales!A1:D4' }])).needless[0]).toContain(
      'already',
    );
  });
});

describe('what is made of a table', () => {
  const orders = (): SheetsGiven => ({
    Orders: {
      cells: [
        ['Date', 'Region', 'Amount', 'State'],
        [46030, 'North', 100, 'Paid'],
        [46040, 'South', 50, 'Open'],
        [46060, 'North', 25.5, 'Paid'],
        [46090, null, 10, 'Paid'],
        [46100, 'A*', 5, ' paid'],
      ],
      formats: { 'A2:A6': 'yyyy-mm-dd', 'C2:C6': '$#,##0.00' },
    },
  });
  it('is a summary with formulas that go on working', async () => {
    const book = bookWith(orders());
    const { changes } = await change(book, [
      {
        op: 'summarize',
        from: 'Orders',
        by: 'Region',
        show: ['sum Amount', 'count'],
        to: 'Regions',
      },
    ]);
    expect(changes[0]).toMatchObject({
      ...{ kind: 'summary', groups: 4, onNew: 'Regions' },
      ...{ by: ['Region'], show: ['Amount', 'Count'] },
    });
    expect(shown(book, 'Regions!A1:C6')).toEqual([
      ['Region', 'Amount', 'Count'],
      ['North', 125.5, 2],
      ['South', 50, 1],
      ['A*', 5, 1],
      ['(blank)', 10, 1],
      ['Total', 190.5, 5],
    ]);
    expect(written(book, 'Regions!B2:C2')).toEqual([
      ['=SUMIFS(Orders!$C$2:$C$6,Orders!$B$2:$B$6,$A2)', '=COUNTIFS(Orders!$B$2:$B$6,$A2)'],
    ]);
    expect(written(book, 'Regions!B4:B5')).toEqual([
      ['=SUMIFS(Orders!$C$2:$C$6,Orders!$B$2:$B$6,"=A~*")'],
      ['=SUMIFS(Orders!$C$2:$C$6,Orders!$B$2:$B$6,"=")'],
    ]);
    expect(cellsOf(book, 'Regions!B2:C6').formats).toEqual([
      { range: 'B2:B6', code: '$#,##0.00' },
      { range: 'C2:C6', code: '#,##0' },
    ]);
    book.type('Orders!C3', 60);
    expect(shown(book, 'Regions!B3')).toEqual([[60]]);
  });

  it('puts dates into periods, and takes only some rows', async () => {
    const book = bookWith(orders());
    await change(book, [
      { op: 'summarize', by: 'Date by month', show: 'sum Amount', to: 'Months' },
      { op: 'summarize', by: 'Date by quarter', show: 'average Amount', to: 'Quarters' },
      {
        ...{ op: 'summarize', by: 'Region', show: 'sum Amount', to: 'Orders!F1', total: false },
        where: { column: 'State', is: 'Paid' },
      },
    ]);
    expect(shown(book, 'Months!A2:B5')).toEqual([
      [46023, 150],
      [46054, 25.5],
      [46082, 15],
      ['Total', 190.5],
    ]);
    expect(cellsOf(book, 'Months!A2:A5').formats[0].code).toBe('yyyy-mm');
    expect(shown(book, 'Quarters!A1:B3')).toEqual([
      ['Quarter', 'Average Amount'],
      ['2026-Q1', 38.1],
      [null, null],
    ]);
  });

  it('writes what the rows say where a formula would say something else', async () => {
    const book = bookWith(orders());
    await change(book, [
      {
        ...{ op: 'summarize', by: 'Region', show: 'sum Amount', to: 'Paid', total: false },
        where: { column: 'State', is: 'Paid' },
      },
    ]);
    // “ paid” is paid here, and not for Excel.
    expect(written(book, 'Paid!A2:B4')).toEqual([
      ['North', '=SUMIFS(Orders!$C$2:$C$6,Orders!$B$2:$B$6,$A2,Orders!$D$2:$D$6,"=Paid")'],
      ['A*', 5],
      ['(blank)', '=SUMIFS(Orders!$C$2:$C$6,Orders!$B$2:$B$6,"=",Orders!$D$2:$D$6,"=Paid")'],
    ]);
  });

  it('is a chart beside it, of the columns that are named or that have numbers', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'chart', type: 'bar', data: 'Sales', values: ['Total'], title: 'Totals' },
      { op: 'chart', type: 'line', data: 'Sales!A1:B4' },
    ]);
    expect(changes).toMatchObject([
      {
        sheet: 'Sales',
        chart: {
          ...{ type: 'bar', title: 'Totals', at: 'F1', labels: 'Sales!A2:A4' },
          series: [{ nameAt: 'Sales!D1', values: 'Sales!D2:D4' }],
        },
      },
      {
        chart: {
          ...{ type: 'line', title: 'Units', at: 'F18' },
          series: [{ nameAt: 'Sales!B1', values: 'Sales!B2:B4' }],
        },
      },
    ]);
    expect(await only(sales(), { op: 'chart', data: 'Sales', values: ['Region'] })).toContain(
      'texts',
    );
    expect(await only(sales(), { op: 'chart', data: 'Sales', values: ['Cost'] })).toContain(
      'There are Region, Units, Price, Total',
    );
  });

  it('has its rows as lines, when the columns are months', async () => {
    const book = bookWith({
      Plan: [
        ['Team', 'Jan', 'Feb', 'Mar'],
        ['A', 1, 2, 3],
        ['B', 4, 5, 6],
      ],
    });
    const { changes } = await change(book, [{ op: 'chart', type: 'line', by: 'rows' }]);
    expect(changes[0]).toMatchObject({
      chart: {
        ...{ labels: 'Plan!B1:D1', title: 'A, B' },
        series: [
          { nameAt: 'Plan!A2', values: 'Plan!B2:D2' },
          { nameAt: 'Plan!A3', values: 'Plan!B3:D3' },
        ],
      },
    });
  });

  it('is a new sheet with formulas, parts, totals and dropdowns', async () => {
    const book = bookWith(sales());
    await change(book, [
      {
        ...{
          op: 'sheet',
          name: 'Budget: 2026',
          headers: ['Item', 'Plan', 'Actual', 'Left', 'State'],
        },
        rows: [
          ['Home', null, null, null, null],
          ['Rent', 1200, '1,150', '=B3-C3', 'ok'],
          ['Power', 90, 100, '=B4-C4', 'over'],
          { Item: 'Sales', Plan: '=Sales!D5', State: 'ok' },
        ],
        ...{ formats: [null, 'currency', 'currency', 'currency'], total: true },
        options: { State: ['ok', 'over'] },
      },
    ]);
    expect(written(book, 'Budget 2026!A1:E6')).toEqual([
      ['Item', 'Plan', 'Actual', 'Left', 'State'],
      ['Home', null, null, null, null],
      ['Rent', 1200, 1150, '=B3-C3', 'ok'],
      ['Power', 90, 100, '=B4-C4', 'over'],
      ['Sales', '=Sales!D5', null, null, 'ok'],
      ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)', null],
    ]);
    const own = book.sheets.find(({ name }) => name === 'Budget 2026')!;
    expect(own.options).toMatchObject([{ range: 'E2:E5', list: ['ok', 'over'] }]);
    expect(own.frozen).toEqual({ rows: 1, columns: 0 });
    expect(await only(sales(), { op: 'sheet', name: 'notes', headers: ['a'] })).toContain(
      'already',
    );
  });
});

describe('a new sheet from a model that writes it its own way', () => {
  it('may have its formats by range or by name, and its choices under another name', async () => {
    const tasks = async (more: object) => {
      const book = bookWith({ Sheet1: [] });
      const { refused } = await change(book, [
        {
          ...{ op: 'sheet', name: '进度', headers: ['任务', '开始', '天数', '结束', '状态'] },
          rows: [
            ['一', '2026-01-05', '5', '=[@开始]+[@天数]', '进行中'],
            ['二', '2026-01-10', '3', '=[@开始]+[@天数]', '未开始'],
          ],
          ...more,
        },
      ]);
      expect(refused).toEqual([]);
      const { formats } = cellsOf(book, '进度!B2:D3');
      return { book, formats: formats.map(({ range, code }) => [range, code]) };
    };
    const ranges = await tasks({
      formats: [
        { range: '进度!A1:E1', bold: true, fill: '#E9EEF8' },
        { range: '进度!B2:B3', number: 'dd-mmm-yyyy' },
        { range: '进度!C2:C3', number: 'integer' },
        { range: '进度!D2:D3', number: 'general' },
      ],
      options: { State: ['未开始', '进行中', '已完成'] },
    });
    // “general” for what gives a date is no wish to see a plain number.
    expect(ranges.formats).toEqual([
      ['B2:B3', 'dd-mmm-yyyy'],
      ['C2:C3', '#,##0'],
      ['D2:D3', 'dd-mmm-yyyy'],
    ]);
    const sheet = ranges.book.sheets.find(({ name }) => name === '进度')!;
    expect(sheet.options.map(({ range }) => range)).toEqual(['E2:E3']);
    const named = await tasks({ formats: { 天数: '0.0', 开始: 'date' } });
    expect(named.formats).toEqual([
      ['B2:B3', 'yyyy-mm-dd'],
      ['C2:C3', '0.0'],
      ['D2:D3', 'yyyy-mm-dd'],
    ]);
  });
});

describe('a new sheet from a model that counts badly', () => {
  it('can have formulas with the names of its columns', async () => {
    const book = bookWith({ S: [] });
    await change(book, [
      {
        ...{ op: 'sheet', name: 'Budget', headers: ['Item', 'Plan', 'Actual', 'Left'] },
        rows: [
          ['Home', null, null, null],
          ['Rent', 1200, 1150, '=[Plan]-[Actual]'],
          ['Power', 90, 100, '=[Plan]-[Actual]'],
        ],
        total: true,
      },
    ]);
    expect(written(book, 'Budget!A3:D5')).toEqual([
      ['Rent', 1200, 1150, '=B3-C3'],
      ['Power', 90, 100, '=B4-C4'],
      ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)'],
    ]);
  });

  const years = (): SheetsGiven => ({
    '2025': [
      ['Month', 'Revenue', 'Cost'],
      ['Jan', 150, 101],
      ['Feb', 152, 104],
      ['Mar', 149, 110],
    ],
    '2026': [
      ['Month', 'Revenue', 'Cost'],
      ['Jan', 184, 141],
      ['Feb', 179, 143],
      ['Mar', 171, 146],
    ],
  });
  it('gets the sums that were copied as formulas', async () => {
    const book = bookWith(years());
    const { changes } = await change(book, [
      {
        ...{ op: 'sheet', name: 'Trend', headers: ['Year', 'Revenue', 'Cost', 'Goal', 'Best'] },
        rows: [
          ['2025', 451, 315, 500, 152],
          ['2026', 534, 430, 600, 184],
        ],
      },
    ]);
    expect(changes).toMatchObject([{ kind: 'sheet' }]);
    expect(written(book, 'Trend!A2:E3')).toEqual([
      ['2025', "=SUM('2025'!B2:B4)", "=SUM('2025'!C2:C4)", 500, 152],
      ['2026', "=SUM('2026'!B2:B4)", "=SUM('2026'!C2:C4)", 600, 184],
    ]);
  });
  it('has formulas in the rows they are for', async () => {
    const book = bookWith(years());
    await change(book, [
      {
        ...{ op: 'sheet', name: 'Trend', headers: ['Year', 'In', 'Out', 'Left', 'Change'] },
        // The first row is row 2, and these were written for row 3.
        rows: [
          ['2025', 451, 315, '=B3-C3', null],
          ['2026', 534, 430, '=B4-C4', '=(B3-B2)/B2'],
        ],
        total: true,
      },
    ]);
    expect(written(book, 'Trend!D2:E4')).toEqual([
      ['=B2-C2', null],
      ['=B3-C3', '=(B3-B2)/B2'],
      ['=SUM(D2:D3)', null],
    ]);
  });
  it('is told the letters of the columns when a formula goes wrong', async () => {
    const wrong = { op: 'column', table: '2025', name: 'Profit', formula: '=C2-D2' };
    expect(await only(years(), wrong)).toContain('A Month, B Revenue, C Cost');
  });
});

describe('several changes in one answer', () => {
  it('may name a sheet as it is called afterwards', async () => {
    const book = bookWith(sales());
    const { changes } = await change(book, [
      { op: 'rename', sheet: 'Sales', name: 'Orders 2026' },
      { op: 'set', range: "'Orders 2026'!F1", value: 'x' },
      { op: 'chart', data: 'Orders 2026', values: ['Units'], title: 'Units' },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual(['rename', 'set', 'chart']);
    expect(shown(book, "'Orders 2026'!F1")).toEqual([['x']]);
    expect(book.info().sheets[0]).toMatchObject({ name: 'Orders 2026', charts: [{}] });
  });

  it('see what those before them have made', async () => {
    const book = bookWith({
      Orders: [
        ['Dept', 'Units', 'Price'],
        ['Sales', 2, 10],
        ['sales ', 3, 10],
        ['Office', 1, 7],
        ['Office', 1, 7],
        ['HR', 9, 1],
      ],
    });
    const { changes, after } = await change(book, [
      { op: 'chart', type: 'column', data: 'By dept', title: 'By dept' },
      { op: 'summarize', from: 'Orders', by: 'Dept', show: 'sum Revenue', to: 'By dept' },
      { op: 'sort', table: 'Orders', by: 'Revenue descending' },
      { op: 'column', table: 'Orders', name: 'Revenue', formula: '=B2*C2' },
      { op: 'dedupe', table: 'Orders' },
      { op: 'clean', range: 'Orders' },
    ]);
    expect(changes.map(({ kind }) => kind)).toEqual([
      ...['column', 'clean', 'delete', 'sort', 'summary', 'chart'],
    ]);
    expect(written(book, 'Orders!A1:D6')).toEqual([
      ['Dept', 'Units', 'Price', 'Revenue'],
      ['Sales', 3, 10, '=B2*C2'],
      ['Sales', 2, 10, '=B3*C3'],
      ['HR', 9, 1, '=B4*C4'],
      ['Office', 1, 7, '=B5*C5'],
      [null, null, null, null],
    ]);
    expect(shown(book, 'By dept!A1:B5')).toEqual([
      ['Dept', 'Revenue'],
      ['Sales', 50],
      ['HR', 9],
      ['Office', 7],
      ['Total', 66],
    ]);
    expect(changes[5]).toMatchObject({
      chart: { series: [{ nameAt: "'By dept'!B1", values: "'By dept'!B2:B4" }] },
    });
    // What it was tried out with says the same.
    const grid = after.grids.get('By dept')!;
    expect([grid.value(2, 2), grid.value(5, 2)]).toEqual([50, 66]);
  });

  it('make a sheet before others that refer to it', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'set', range: 'F1:G1', values: [['Rate', '=Inputs!B2']] },
      {
        op: 'sheet',
        name: 'Result',
        headers: ['What', 'Amount'],
        rows: [['Net', '=Sales!D5*Inputs!B2']],
      },
      { op: 'sheet', name: 'Inputs', headers: ['Name', 'Value'], rows: [['Rate', 0.8]] },
    ]);
    expect(shown(book, 'Result!B2')).toEqual([[82.4 - 2.4]]);
    expect(shown(book, 'Sales!G1')).toEqual([[0.8]]);
  });

  it('go on after one that can’t be made, and say so in their order', async () => {
    const book = bookWith(sales());
    const { changes, refused } = await change(
      book,
      [
        { op: 'chart', data: 'Nowhere' },
        { op: 'set', range: 'A9', value: 'x' },
        { op: 'set', range: 'Z1', formula: '=Gone!A1' },
      ],
      { refusals: true },
    );
    expect(changes.map(({ id }) => id)).toEqual(['c2']);
    expect(refused).toHaveLength(2);
    expect(refused[0]).toMatch(/^1\. chart: /);
    expect(refused[1]).toMatch(/^3\. set: /);
  });

  it('stay with the selected cells, when a request is only about those', async () => {
    const book = bookWith(sales());
    const { changes, beyond } = await asked(
      book,
      [
        { op: 'set', range: 'B2', value: 1 },
        { op: 'set', range: 'C2', value: 1 },
      ],
      { only: [{ sheet: 'Sales', top: 2, left: 2, bottom: 4, right: 2 }] },
    );
    expect([changes.length, beyond.length]).toEqual([1, 1]);
  });

  it('are found again where they are, once rows have come and gone since', async () => {
    const book = bookWith(sales());
    book.carryOut([{ do: 'insert', sheet: 'Sales', range: '1:2', move: 'down' }]);
    await change(book, [{ op: 'set', range: 'B2', value: 99 }], {
      shifts: [
        {
          area: { sheet: 'Sales', top: 1, left: 1, bottom: 2, right: 16_384 },
          ...{ added: true, along: 'rows' },
        },
      ],
    });
    expect(shown(book, 'A4:B4')).toEqual([['North', 99]]);
  });
});

describe('a formula in cells for texts', () => {
  const list = (): SheetsGiven => ({
    List: {
      cells: [
        ['Code', 'Day', 'Units'],
        ['007', 46030, 5],
        ['008', 46061, 7],
      ],
      formats: { 'A2:A3': '@', 'B2:B3': 'yyyy-mm-dd' },
    },
  });
  // Excel would keep the formula itself as a text there, without a word.
  it('works all the same, whatever format is asked for', async () => {
    const book = bookWith(list());
    const month = {
      op: 'column',
      name: 'Month',
      formula: '=TEXT([Day],"yyyy-mm")',
      format: 'text',
    };
    await change(book, [month]);
    expect(shown(book, 'D2:D3')).toEqual([['2026-01'], ['2026-02']]);
    // Codes stay as they are, and show no sign that keeps them.
    await change(book, [{ op: 'append', table: 'List', rows: [['009', '2026-03-01', 1]] }]);
    await change(book, [{ op: 'set', range: 'A3', value: '018' }]);
    expect(shown(book, 'A2:A4').flat()).toEqual(['007', '018', '009']);
    await change(book, [{ op: 'set', range: 'A2:A3', formula: '=C2*2' }]);
    expect(shown(book, 'A2:A4').flat()).toEqual([10, 14, '009']);
    await change(book, [
      {
        ...{ op: 'sheet', name: 'New', headers: ['Item', 'Code'], formats: [null, 'text'] },
        rows: [
          ['Tea', '=List!C2+1'],
          ['Cups', '012'],
        ],
      },
    ]);
    expect(shown(book, 'New!B2:B3')).toEqual([[6], ['012']]);
  });
});

describe('a column of texts', () => {
  it('has no sum', async () => {
    const book = bookWith(sales());
    await change(book, [
      { op: 'column', name: 'Label', formula: '=A2&": "&B2' },
      { op: 'column', name: 'Start', formula: '=IFERROR(LEFT(A2,2),"")' },
    ]);
    expect(written(book, 'E5:F5')).toEqual([[null, null]]);
  });
});

describe('what is there already', () => {
  it('is made anew after Undo, when it came from the last changes', async () => {
    const op = { op: 'summarize', from: 'Sales', by: 'Region', show: 'sum Total', to: 'Notes' };
    expect(await only(sales(), op)).not.toContain('undo');
    const { refused } = await asked(bookWith(sales()), [op], { can: { undo: true } });
    expect(refused[0]).toContain('{"op":"undo"}');
  });
  it('is called by the title that is seen', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'chart', data: 'Sales', values: ['Units'], title: 'Units sold' }]);
    const { changes } = await asked(book, [{ op: 'chart', name: 'Units sold', type: 'line' }]);
    expect(changeText(changes[0])).toBe('图表“Units sold”改成折线图');
  });
  it('can be a chart that gets another kind, or goes', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'chart', data: 'Sales', title: 'Units' }]);
    const [{ name }] = book.info().sheets[0].charts;
    const { changes } = await change(book, [{ op: 'chart', name: 'units', type: 'line' }]);
    expect(changes).toMatchObject([{ kind: 'rechart', sheet: 'Sales', name, type: 'line' }]);
    expect(book.info().sheets[0].charts).toMatchObject([{ title: 'Units', type: 'line' }]);
    const { refused } = await asked(book, [{ op: 'chart', name: 'Costs', type: 'bar' }]);
    expect(refused[0]).toContain('There are “Units”');
    await change(book, [{ op: 'delete', chart: 'Units' }]);
    expect(book.info().sheets[0].charts).toEqual([]);
  });

  it('is one chart still when the model describes it anew', async () => {
    const book = bookWith(sales());
    await change(book, [{ op: 'chart', data: 'Sales', values: ['Units'], title: 'Units' }]);
    const again = { op: 'chart', name: 'Units', type: 'line', data: 'Sales', values: ['Units'] };
    const { changes } = await change(book, [again]);
    expect(changes).toMatchObject([{ kind: 'rechart', type: 'line' }]);
    expect(book.info().sheets[0].charts).toMatchObject([{ type: 'line', title: 'Units' }]);
    // A name for one that isn’t there is its title.
    const other = await change(book, [{ ...again, name: 'Units by region' }]);
    expect(other.changes).toMatchObject([{ kind: 'chart', chart: { title: 'Units by region' } }]);
    const { refused } = await asked(book, [{ op: 'delete', chart: 'Units', series: 'Units' }]);
    expect(refused.join()).toContain('a line of a chart');
  });
  it('can be shown in part, by what is in its columns', async () => {
    const book = bookWith({
      Orders: {
        cells: [
          ['Date', 'State', 'Amount'],
          [46030, 'Paid', 1200],
          [46060, ' paid', 80],
          [46100, 'Open', 300],
        ],
        formats: { 'A2:A4': 'yyyy-mm-dd', 'C2:C4': '#,##0' },
      },
    });
    const { changes } = await change(book, [
      {
        ...{ op: 'view', sheet: 'Orders' },
        where: [
          { column: 'State', is: 'Paid' },
          { column: 'Date', from: '2026-01-01', to: '2026-01-31' },
          { column: 'Amount', above: 100 },
        ],
      },
    ]);
    expect(changes[0]).toMatchObject({ kind: 'view', rows: 1 });
    expect(book.sheets[0].filter).toMatchObject({
      range: 'A1:C4',
      by: [
        { column: 1, values: ['Paid', ' paid'] },
        { column: 0, meets: ['>=46023', '<=46053'] },
        { column: 2, meets: ['>100'] },
      ],
    });
    // None that is like it is worth knowing, and no reason to hide them all.
    const none = async (where: object) =>
      (await asked(book, [{ op: 'view', sheet: 'Orders', where }])).refused[0];
    expect(await none({ column: 'Amount', above: 5000 })).toBe(
      '1. view: no row of Orders!A1:C4 is like that: Amount goes from 80 to 1200. Say so, and leave changes empty',
    );
    expect(await none({ column: 'State', is: 'Late' })).toContain('State is Paid, ');
    // A value of another column, on this sheet or on another one.
    const own = bookWith({
      ...sales(),
      Sums: [
        ['Item', 'Units'],
        ['Tea', 5],
        ['Cups', 7],
      ],
    });
    const where = { column: 'Item', is: 'north' };
    expect((await asked(own, [{ op: 'view', sheet: 'Sums', where }])).refused[0]).toContain(
      'Item is Tea, Cups. “north” is in the column Region of Sales!A1:D5',
    );
    expect(await none({ column: 'Date', from: '2027-01-01' })).toContain(
      'Date goes from 2026-01-08 to 2026-03-19',
    );
    // What is on is on.
    await change(book, [{ op: 'view', freeze: true }]);
    const again = await asked(book, [{ op: 'view', sheet: 'Orders', freeze: true }]);
    expect(again).toMatchObject({ changes: [], refused: [] });
    expect(again.needless[0]).toContain('“Orders” is frozen like that already');
    // Rows that a filter hides aren't sorted by Excel, so nothing is until it is off.
    const { refused } = await asked(book, [{ op: 'sort', by: 'Amount' }]);
    expect(refused[0]).toContain('Take it off first');
    await change(book, [
      { op: 'view', filter: false },
      { op: 'format', range: 'A1:C1', bold: true },
    ]);
    expect(book.sheets[0].filter).toBeUndefined();
  });
});

describe('what is shown of a change before it is made', () => {
  it('is what is in its first cells, and what will be', async () => {
    const book = bookWith({
      Sales: {
        cells: sales().Sales as Cell[][],
        formats: { 'C2:C4': '$0.00', 'D2:D5': '$#,##0.00' },
      },
    });
    const { changes } = await asked(book, [
      { op: 'compute', range: 'C2:C4', times: 1.05 },
      { op: 'column', name: 'Share', after: 'Region', formula: '=D2/D$5', format: 'percent' },
      { op: 'set', range: 'A3', value: 'Sud' },
      { op: 'summarize', by: 'Region', show: 'sum Total', to: 'All' },
      { op: 'set', range: 'H1', formula: '=UNHEARD(1)' },
    ]);
    const shown = Object.fromEntries(changes.map(({ id, preview }) => [id, preview]));
    expect(shown.c1).toEqual({
      count: 3,
      cells: [
        { at: 'D2', was: '$4.00', now: '$4.20' },
        { at: 'D3', was: '$4.00', now: '$4.20' },
        { at: 'D4', was: '$5.00', now: '$5.25' },
      ],
    });
    expect(shown.c2?.cells?.slice(0, 2)).toEqual([
      { at: 'B1', now: 'Share' },
      { at: 'B2', now: '40.0%' },
    ]);
    expect(shown.c3).toEqual({ count: 1, cells: [{ at: 'A3', was: 'South', now: 'Sud' }] });
    expect(shown.c4).toEqual({
      count: 5,
      rows: [
        ['Region', 'Total'],
        ['North', '$42.00'],
        ['East', '$42.00'],
        ['Sud', '$21.00'],
        ['Total', '$105.00'],
      ],
    });
    expect(shown.c5?.cells).toEqual([{ at: 'I1', was: '', now: '=UNHEARD(1)' }]);
  });

  it('says that a text becomes a number, where both look the same', async () => {
    const book = bookWith({
      S: [
        ['Name', 'Units'],
        ['a ', '24'],
        ['b', '1,200'],
        ['c', 7],
        ['d', 9],
      ],
    });
    const { changes } = await asked(book, [{ op: 'clean', range: 'S' }]);
    expect(changes[0].preview?.cells).toEqual([
      { at: 'A2', was: 'a ', now: 'a' },
      { at: 'B2', was: '24', now: '24', text: true },
      { at: 'B3', was: '1,200', now: '1200' },
    ]);
  });
});

describe('a rule in words', () => {
  const textOf = async (
    cells: Entry[][],
    format: string,
    when: string,
    language: 'en' | 'zh-CN',
  ) => {
    const book = bookWith({ S: { cells, formats: { 'B2:B4': format } } });
    const { changes } = await asked(book, [{ op: 'highlight', range: 'S!B2:B4', when }]);
    setUiLanguage(language);
    const text = changeText(changes[0]);
    setUiLanguage('zh-CN');
    return text;
  };
  it('has its limits as the cells show them', async () => {
    const rates = [
      ['Part', 'Share'],
      ['a', 0.25],
      ['b', 0.75],
      ['c', 0.5],
    ];
    expect(await textOf(rates, '0%', '< 0.705', 'en')).toBe(
      'S!B2:B4: cells below 70.5% get a color',
    );
    expect(await textOf(rates, '0%', '< 0.7', 'zh-CN')).toBe('S!B2:B4：小于 70% 的单元格变色');
    const days = [
      ['Task', 'Due'],
      ['a', 46030],
      ['b', 46100],
      ['c', 46200],
    ];
    expect(await textOf(days, 'yyyy-mm-dd', '< 2026-03-01', 'en')).toBe(
      'S!B2:B4: cells below 2026-03-01 get a color',
    );
    expect(await textOf(rates, 'General', 'between 1 and 5', 'zh-CN')).toBe(
      'S!B2:B4：1 到 5 之间的单元格变色',
    );
  });
});
