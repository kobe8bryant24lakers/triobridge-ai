import { t } from '../i18n';
import { NUMBER_FORMATS, tableMatrix } from '../core/structured-output';
import type { TableContent } from '../core/types';
import { memoryWorkbook, type MemoryWorkbook } from '../workbook/memory';
import { addressOf } from '../workbook/refs';
import type { Entry, Step } from '../workbook/types';
import { getComplexSamples, type DemoScenario } from './complex-samples';

/** A table as steps that put it on a new sheet. */
export function sheetOf(table: TableContent, after?: string): Step[] {
  const { name, headers, rows, formats } = table;
  const all = { sheet: name, top: 1, left: 1, bottom: rows.length + 1, right: headers.length };
  return [
    { do: 'addSheet', name, ...(after && { after }) },
    ...formats.map((format, i): Step => ({
      ...{ do: 'style', sheet: name, look: { number: NUMBER_FORMATS[format] } },
      range: addressOf({ ...all, top: 2, left: i + 1, right: i + 1 }, false),
    })),
    {
      ...{ do: 'write', sheet: name, range: addressOf(all, false) },
      cells: tableMatrix(table) as Entry[][],
    },
    {
      ...{ do: 'style', sheet: name, range: addressOf({ ...all, bottom: 1 }, false) },
      look: { bold: true },
    },
  ];
}

/** The workbook of the browser demo: the same sample that Excel's other actions work on. */
export function createDemoWorkbook(scenario: DemoScenario): MemoryWorkbook {
  if (scenario === 'complex') {
    const { table } = getComplexSamples();
    const book = memoryWorkbook([{ name: 'x', cells: [] }]);
    book.carryOut([...sheetOf(table), { do: 'removeSheet', name: 'x' }]);
    book.active = table.name;
    book.log.length = 0;
    return book;
  }
  const [east, south, north] = [t('华东', 'East'), t('华南', 'South'), t('华北', 'North')];
  const book = memoryWorkbook([
    {
      name: t('销售汇总', 'Sales Summary'),
      cells: [
        [t('月份', 'Month'), east, south, north],
        [t('1月', 'January'), 128, 96, 82],
        [t('2月', 'February'), 156, 112, 90],
        [t('3月', 'March'), 184, 138, 108],
        [t('合计', 'Total'), '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)'],
      ],
      formats: { 'B2:D5': '#,##0' },
    },
    {
      // Something to tidy: a text among dates and numbers, spellings, a row that comes twice.
      name: t('订单', 'Orders'),
      cells: [
        [t('日期', 'Date'), t('区域', 'Region'), t('金额', 'Amount'), t('状态', 'Status')],
        [46056, east, 1280, t('已付款', 'Paid')],
        ['2026/2/11', `${south} `, 960, t('未付款', 'Open')],
        [46070, north, '1,150', t('已付款', 'Paid')],
        [46070, north, '1,150', t('已付款', 'Paid')],
        [46082, east, -240, t('已退款', 'Refunded')],
        [46091, south, 1720, t('未付款', 'Open')],
      ],
      formats: { 'A2:A7': 'yyyy-mm-dd', 'C2:C7': '#,##0' },
    },
  ]);
  const { name } = book.sheets[0];
  book.carryOut([
    { do: 'style', sheet: name, range: 'A1:D1', look: { bold: true, fill: '#E9EEF8' } },
    { do: 'style', sheet: name, range: 'A5:D5', look: { bold: true } },
    {
      ...{ do: 'style', sheet: book.sheets[1].name, range: 'A1:D1' },
      look: { bold: true, fill: '#E9EEF8' },
    },
  ]);
  book.selected = ['A1:D5'];
  book.log.length = 0;
  return book;
}
