import { afterEach, describe, expect, it } from 'vitest';
import { applyChanges, takeBack } from '../src/agent/book/apply';
import { readBook } from '../src/agent/book/read';
import { resolveChanges } from '../src/agent/book/changes';
import { setUiLanguage } from '../src/i18n';
import { bookWith, shown, stateOf, type SheetsGiven } from './helpers/book';
import { windowOn } from './helpers/window';

afterEach(() => setUiLanguage('zh-CN'));
const shops = (): SheetsGiven => ({
  Shops: {
    cells: [
      ['Shop', 'Revenue', 'Cost', 'State'],
      ['Mitte', 1200, 900, 'open'],
      ['Nord', 800, 700, 'Open '],
      ['West', 500, 650, 'open'],
      ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', null],
    ],
    formats: { 'B2:C5': '#,##0' },
  },
  'My notes': [
    ['What', 'Sum'],
    ['All', '=Shops!B5'],
  ],
});

describe('the workbook in the separate window', () => {
  it('is read as it is, with an id of its own', async () => {
    const book = bookWith(shops());
    const { access, asked } = windowOn(book);
    const read = await readBook(access, { words: '' });
    const direct = await readBook(book, { words: '' });
    expect(read.info).toEqual({ ...direct.info, id: read.info.id });
    expect(read.info.id).toMatch(/^[0-9a-f-]{36}$/);
    expect(read.grids.get('Shops')!.formula(5, 2)).toBe('=SUM(B2:B4)');
    // Once to see what there is, and once for the cells of all sheets.
    expect(asked.map(({ op }) => op)).toEqual(['workbook', 'workbookRun']);
  });

  it('is changed by all there is to do, and is as it was after Undo', async () => {
    const book = bookWith(shops());
    const before = stateOf(book);
    const { access } = windowOn(book);
    const read = await readBook(access, { words: '' });
    const { changes, refused } = resolveChanges(
      [
        { op: 'clean', range: 'Shops!A1:D5' },
        { op: 'column', table: 'Shops', name: 'Margin', formula: '=(B2-C2)/B2', format: 'percent' },
        { op: 'compute', range: 'Shops!C2:C4', times: 1.05 },
        { op: 'sort', table: 'Shops', by: [{ column: 'Revenue', descending: true }] },
        { op: 'insert', rows: '3:3', values: [['Ost', 10, 20, 'open']] },
        { op: 'delete', rows: [4] },
        { op: 'format', range: 'Shops!A1:E1', bold: true, fill: '#E9EEF8', border: 'outline' },
        { op: 'highlight', range: 'Shops!E2:E4', when: '< 0', color: '#C00000' },
        { op: 'options', range: 'Shops!D2:D4', list: ['open', 'closed'] },
        { op: 'view', sheet: 'Shops', freeze: true, filter: true },
        { op: 'chart', type: 'column', data: 'Shops', labels: 'Shop', values: ['Revenue'] },
        { op: 'summarize', from: 'Shops', by: 'State', show: ['sum Revenue'], to: 'By state' },
        { op: 'sheet', name: 'Plan', headers: ['Month', 'Amount'], rows: [['Jan', 1]] },
        { op: 'table', range: 'My notes!A1:B2', name: 'Notes' },
        { op: 'rename', sheet: 'My notes', name: 'Notes' },
      ],
      read,
    );
    expect(refused).toEqual([]);
    const applied = await applyChanges(access, changes, read);
    expect(applied.refused).toBeUndefined();
    expect(applied.done).toHaveLength(changes.length);
    expect(book.info().sheets.map(({ name }) => name)).toContain('Plan');
    await takeBack(access, read.info.id, applied.undo);
    expect(stateOf(book)).toEqual(before);
  });

  it('says in the language of the page what Excel says', async () => {
    const book = bookWith(shops());
    const { access, state } = windowOn(book);
    const { id } = await access.overview();
    book.refuse = () => 'Excel 没有接受这项改动。';
    const steps = [{ do: 'select' as const, sheet: 'Shops', range: 'A1' }];
    expect(await access.run(steps, id)).toEqual({
      replies: [],
      failed: 'Excel 没有接受这项改动。',
    });
    state.name = 'Other.xlsx';
    await expect(access.run(steps, id)).rejects.toThrow('当前是另一个工作簿');
  });

  it('is asked one thing after the other', async () => {
    const book = bookWith(shops());
    const { access } = windowOn(book);
    // A click on a cell can come in the middle of a request.
    const [one, , { replies }] = await Promise.all([
      access.overview(),
      access.overview(),
      access
        .overview()
        .then(({ id }) => access.run([{ do: 'cells', sheet: 'Shops', range: 'A1:B2' }], id)),
    ]);
    expect(one.name).toBe(book.info().name);
    expect(replies[0].values).toEqual(shown(book, 'A1:B2'));
  });
});
