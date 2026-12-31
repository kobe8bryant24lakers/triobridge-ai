import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import { createWorkbookAccess } from '../src/office/workbook';
import { inR1C1 } from '../src/workbook/refs';
import type { Step } from '../src/workbook/types';

/**
 * An Excel that notes what is set and called, by its path from the workbook, and answers reads
 * from `answers`. A sheet is called by its name and a range by its address.
 */
function excel(answers: Record<string, unknown> = {}, broken?: string) {
  const log: string[] = [];
  let failing = false;
  const pathOf = (value: unknown) =>
    (value as { path?: string } | undefined)?.path ?? JSON.stringify(value);
  const make = (path: string): unknown =>
    new Proxy(() => undefined, {
      get(_, key) {
        if (key === 'path') return path;
        if (key === 'then' || typeof key === 'symbol') return undefined;
        const at = `${path}${path && '.'}${key}`
          .replace(/^workbook\.worksheets\.getItem\("([^"]+)"\)/, '$1')
          .replace(/\.getRange\("([^"]+)"\)/, '!$1');
        return at in answers ? answers[at] : make(at);
      },
      set(_, key, value) {
        log.push(`${path}.${String(key)} = ${pathOf(value)}`);
        if (broken && log[log.length - 1].includes(broken)) failing = true;
        return true;
      },
      apply(_, _this, args: unknown[]) {
        const call = `${path}(${args.map(pathOf).join(', ')})`
          .replace(/^workbook\.worksheets\.getItem\("([^"]+)"\)$/, '$1')
          .replace(/\.getRange\("([^"]+)"\)$/, '!$1');
        const reads = /(?:^|\.)(?:load|get\w*|suspend\w*)$/.test(path);
        if (!reads) log.push(call);
        if (broken && !reads && call.includes(broken)) failing = true;
        return call in answers ? answers[call] : make(call);
      },
    });
  const context = {
    workbook: make('workbook'),
    sync: async () => {
      if (failing) throw Object.assign(new Error('The range is protected.'), { code: 'X' });
    },
  };
  vi.stubGlobal('Excel', {
    run: async (_options: unknown, batch: (own: typeof context) => unknown) => batch(context),
    RangeCopyType: { formats: 'Formats' },
  });
  return log;
}
beforeEach(() => {
  setUiLanguage('en');
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: () => true } } });
});
afterEach(() => {
  vi.unstubAllGlobals();
  setUiLanguage('zh-CN');
});
const run = async (steps: Step[]) => createWorkbookAccess()!.run(steps, 'pane');
const done = async (step: Step, answers = {}) => {
  const log = excel(answers);
  const { replies, failed } = await run([step]);
  expect(failed).toBeUndefined();
  return { log, reply: replies[0] };
};
const on = { sheet: 'S' };

describe('the workbook of the pane', () => {
  it('needs an Excel that is new enough', () => {
    vi.stubGlobal('Office', { context: { requirements: { isSetSupported: () => false } } });
    expect(createWorkbookAccess()).toBeUndefined();
  });

  it('tells what is in it', async () => {
    const none = { isNullObject: true, load: () => undefined };
    const at = (address: string) => ({ isNullObject: false, address, load: () => undefined });
    const sheet = (name: string, more: object) => ({
      ...{ name, visibility: 'Visible', load: () => undefined },
      getUsedRangeOrNullObject: () => at(`'${name}'!A1:D9`),
      protection: { protected: false, load: () => undefined },
      tables: { items: [], load: () => undefined },
      charts: { items: [], load: () => undefined },
      pivotTables: { items: [], load: () => undefined },
      freezePanes: { getLocationOrNullObject: () => none },
      autoFilter: { enabled: false, load: () => undefined, getRangeOrNullObject: () => none },
      ...more,
    });
    excel({
      'workbook.name': 'Shop.xlsx',
      'workbook.application.calculationMode': 'Manual',
      'workbook.names.items': [
        { name: 'Rate', formula: '=Orders!$B$1', visible: true, type: 'Range' },
        { name: '_hidden', formula: '=1', visible: false, type: 'Range' },
      ],
      'workbook.worksheets.getActiveWorksheet().name': 'Orders',
      'workbook.getSelectedRanges().address': "'My, sheet'!B2:B4,'My, sheet'!D2",
      'workbook.worksheets.items': [
        sheet('Orders', {
          charts: {
            items: [
              { name: 'Chart 1', chartType: 'LineMarkers', title: { text: 'Units' } },
              { name: 'Chart 2', chartType: 'Waterfall', title: { text: '' } },
            ],
            load: () => undefined,
          },
          tables: {
            items: [{ name: 'Sales', showTotals: true, getRange: () => at('Orders!A1:D9') }],
            load: () => undefined,
          },
          freezePanes: { getLocationOrNullObject: () => at('Orders!A1:XFD1') },
          autoFilter: {
            ...{ enabled: true, isDataFiltered: true, load: () => undefined },
            getRangeOrNullObject: () => at('Orders!A1:D8'),
          },
        }),
        sheet('Old', {
          visibility: 'Hidden',
          getUsedRangeOrNullObject: () => none,
          protection: { protected: true, load: () => undefined },
          pivotTables: {
            items: [{ layout: { getRange: () => at('Old!F1:G9') } }],
            load: () => undefined,
          },
        }),
      ],
    });
    expect(await createWorkbookAccess()!.overview()).toEqual({
      ...{ id: 'pane', name: 'Shop.xlsx', active: 'Orders', manual: true },
      selected: ['B2:B4', 'D2'],
      names: [{ name: 'Rate', refers: '=Orders!$B$1' }],
      sheets: [
        {
          ...{ name: 'Orders', used: 'A1:D9' },
          tables: [{ name: 'Sales', range: 'A1:D9', totals: true }],
          charts: [
            { name: 'Chart 1', title: 'Units', type: 'line' },
            { name: 'Chart 2', title: undefined, type: undefined },
          ],
          frozen: { rows: 1, columns: 0 },
          filter: { range: 'A1:D8', hides: true },
        },
        { name: 'Old', hidden: true, locked: true, tables: [], charts: [], pivots: ['F1:G9'] },
      ],
    });
  });

  it('reads cells, formulas and formats, many of them in parts', async () => {
    const { reply } = await done(
      { do: 'cells', ...on, range: 'B2:C3' },
      {
        'S!B2:C3.values': [
          [12, ''],
          ['=x', '#DIV/0!'],
        ],
        'S!B2:C3.formulas': [
          ['=A1*2', ''],
          ['=x', '=1/0'],
        ],
        'S!B2:C3.numberFormat': [
          ['0.00', 'General'],
          ['0.00', 'General'],
        ],
      },
    );
    expect(reply).toEqual({
      values: [
        [12, null],
        ['=x', '#DIV/0!'],
      ],
      formulas: [
        [0, 0, '=A1*2'],
        [1, 1, '=1/0'],
      ],
      formats: [
        { range: 'B2:B3', code: '0.00' },
        { range: 'C2:C3', code: 'General' },
      ],
    });
    const column = (from: number, to: number) =>
      Array.from({ length: to - from + 1 }, (_, i) => [from + i]);
    const { reply: long } = await done(
      { do: 'cells', ...on, range: 'A1:A12000' },
      Object.fromEntries(
        [
          [1, 10_000],
          [10_001, 12_000],
        ].flatMap(([from, to]) =>
          ['values', 'formulas', 'numberFormat'].map((name) => [
            `S!A${from}:A${to}.${name}`,
            column(from, to),
          ]),
        ),
      ),
    );
    expect([long.values!.length, long.values![11_999][0]]).toEqual([12_000, 12_000]);
  });

  it('tells the sign of a currency that is shown, where Excel says $ for its own', async () => {
    const answers = {
      'workbook.name': 'Shop.xlsx',
      'workbook.names.items': [],
      'workbook.worksheets.items': [],
      'S!B2:B3.values': [[12], [5]],
      'S!B2:B3.formulas': [[12], [5]],
      'S!B2:B3.numberFormat': [['$#,##0.00'], ['[$$-409]0']],
    };
    const sign = 'workbook.application.cultureInfo.numberFormat.currencySymbol';
    const told = async (own: object) => {
      excel({ ...answers, ...own });
      const access = createWorkbookAccess()!;
      const { currency } = await access.overview();
      const { replies } = await access.run([{ do: 'cells', ...on, range: 'B2:B3' }], 'pane');
      return [currency, ...replies[0].formats!.map(({ code }) => code)];
    };
    expect(await told({ [sign]: '¥' })).toEqual(['¥', '"¥"#,##0.00', '[$$-409]0']);
    expect(await told({ [sign]: '$' })).toEqual(['$', '$#,##0.00', '[$$-409]0']);
    // An older Excel can't say it.
    const older = (version: string) => Number(version.split('.')[1]) < 17;
    vi.stubGlobal('Office', {
      context: { requirements: { isSetSupported: (_: string, one: string) => older(one) } },
    });
    expect(await told({ [sign]: '¥' })).toEqual([undefined, '$#,##0.00', '[$$-409]0']);
  });

  it('writes, and leaves alone what isn’t given', async () => {
    const { log } = await done({ do: 'write', ...on, range: 'A1:B1', cells: [[null, "'00123"]] });
    expect(log).toEqual([`S!A1:B1.formulas = [[null,"'00123"]]`]);
  });

  it('reads and sets looks', async () => {
    const cell = (bold: boolean, pattern: string) => ({
      format: {
        font: { bold, underline: 'None', color: '#c00000' },
        fill: { pattern, color: '#ffffff' },
        borders: { top: { style: 'Continuous', weight: 'Thin', color: '#bfbfbf' } },
      },
    });
    const { reply } = await done(
      { do: 'looks', ...on, range: 'A1:A2', keys: ['bold', 'color', 'fill', 'lines'] },
      {
        [`S!A1:A2.getCellProperties(${JSON.stringify({
          format: {
            font: {
              bold: true,
              italic: true,
              underline: true,
              color: true,
              size: true,
              name: true,
            },
            fill: { color: true, pattern: true },
            borders: Object.fromEntries(
              ['top', 'bottom', 'left', 'right'].map((one) => [
                one,
                { color: true, style: true, weight: true },
              ]),
            ),
          },
        })})`]: { value: [[cell(true, 'None')], [cell(false, 'Solid')]] },
      },
    );
    const lines = { top: 'thin #BFBFBF', bottom: 'none', left: 'none', right: 'none' };
    expect(reply.blocks).toEqual([
      { range: 'A1', look: { bold: true, color: '#C00000', fill: 'none', lines } },
      { range: 'A2', look: { bold: false, color: '#C00000', fill: '#FFFFFF', lines } },
    ]);
    const { log } = await done({
      ...{ do: 'style', ...on, range: 'A1:B1' },
      look: {
        ...{ number: '0%', bold: true, underline: true, color: '#111111', fill: 'none' },
        ...{
          align: 'center',
          lines: { bottom: 'thin #2447A8', top: 'double #000000', rows: 'none' },
        },
      },
    });
    expect(log).toEqual([
      'S!A1:B1.numberFormat = [["0%","0%"]]',
      'S!A1:B1.format.font.bold = true',
      'S!A1:B1.format.font.underline = "Single"',
      'S!A1:B1.format.font.color = "#111111"',
      'S!A1:B1.format.fill.clear()',
      'S!A1:B1.format.horizontalAlignment = "Center"',
      'S!A1:B1.format.borders.getItem("EdgeBottom").style = "Continuous"',
      'S!A1:B1.format.borders.getItem("EdgeBottom").weight = "Thin"',
      'S!A1:B1.format.borders.getItem("EdgeBottom").color = "#2447A8"',
      'S!A1:B1.format.borders.getItem("EdgeTop").style = "Double"',
      'S!A1:B1.format.borders.getItem("EdgeTop").color = "#000000"',
    ]);
  });

  it('moves, sorts and makes things, and says what was there', async () => {
    const log = excel({
      'S.autoFilter.getRangeOrNullObject()': {
        ...{ isNullObject: false, address: 'S!A1:B9', load: () => undefined },
      },
      'S.freezePanes.getLocationOrNullObject()': {
        ...{ isNullObject: false, address: 'S!A1:XFD2', load: () => undefined },
      },
      'S!C1:C9.dataValidation.type': 'List',
      'S!C1:C9.dataValidation.rule': { list: { source: 'a,b' } },
      'S.charts.getItem("Chart 1").chartType': 'ColumnClustered',
      'S.charts.getItem("Chart 1").title.text': 'Old',
      'S.tables.add("A1:B9", true).name': 'Table1',
      'S!A1:B9.conditionalFormats.add("Custom").id': 'rule 1',
    });
    const { replies, failed } = await run([
      { do: 'insert', ...on, range: '3:4', move: 'down' },
      { do: 'delete', ...on, range: 'B:B', move: 'left' },
      { do: 'sort', ...on, range: 'A2:B9', by: [{ column: 1, down: true }] },
      { do: 'likewise', ...on, range: 'C1:C9', from: 'B1:B9' },
      { do: 'addTable', ...on, range: 'A1:B9' },
      { do: 'totals', ...on, name: 'Table1', range: 'A10:B10', on: true },
      { do: 'removeTable', ...on, name: 'Table1' },
      { do: 'options', ...on, range: 'C1:C9', list: ['x', 'y'] },
      { do: 'freeze', ...on, rows: 0, columns: 1 },
      {
        ...{ do: 'filter', ...on, range: 'A1:B9' },
        by: [
          { column: 0, values: ['North'] },
          { column: 1, meets: ['>=1', '<9'] },
        ],
      },
      { do: 'changeChart', ...on, name: 'Chart 1', type: 'line' },
      {
        ...{ do: 'addRule', ...on, range: 'A1:B9' },
        rule: { when: { is: 'formula', formula: '=$B1>0' }, fill: '#FFF2CC' },
      },
      { do: 'removeSheet', name: 'Old' },
      { do: 'select', ...on, range: 'A1' },
    ]);
    expect(failed).toBeUndefined();
    expect(replies).toEqual([
      ...[{}, {}, {}, {}, { name: 'Table1' }, {}, {}, { list: ['a', 'b'] }],
      ...[{ frozen: { rows: 2, columns: 0 } }, { range: 'A1:B9' }],
      ...[{ chart: { type: 'column', title: 'Old' } }, { name: 'rule 1' }, {}, {}],
    ]);
    expect(log).toEqual([
      'S!3:4.insert("Down")',
      'S!B:B.delete("Left")',
      'S!A2:B9.sort.apply([{"key":1,"ascending":false}], false, false)',
      'S!C1:C9.copyFrom(S!B1:B9, "Formats")',
      'S.tables.add("A1:B9", true)',
      'S.tables.add("A1:B9", true).style = "TableStyleMedium2"',
      'S.tables.getItem("Table1").showTotals = true',
      'S.tables.getItem("Table1").convertToRange()',
      'S!C1:C9.dataValidation.clear()',
      'S!C1:C9.dataValidation.rule = {"list":{"inCellDropDown":true,"source":"x,y"}}',
      'S.freezePanes.unfreeze()',
      'S.freezePanes.freezeColumns(1)',
      'S.autoFilter.remove()',
      'S.autoFilter.apply(S!A1:B9)',
      'S.autoFilter.apply(S!A1:B9, 0, {"filterOn":"Values","values":["North"]})',
      'S.autoFilter.apply(S!A1:B9, 1, {"filterOn":"Custom","criterion1":">=1","criterion2":"<9","operator":"And"})',
      'S.charts.getItem("Chart 1").chartType = "Line"',
      'S!A1:B9.conditionalFormats.add("Custom")',
      'S!A1:B9.conditionalFormats.add("Custom").custom.format.fill.color = "#FFF2CC"',
      'S!A1:B9.conditionalFormats.add("Custom").custom.rule.formulaR1C1 = "=RC2>0"',
      'Old.delete()',
      'S.activate()',
      'S!A1.select()',
    ]);
  });

  it('takes no other validation away', async () => {
    const options: Step = { do: 'options', ...on, range: 'C1:C9', list: ['x'] };
    for (const [type, source] of [
      ['WholeNumber', undefined],
      ['MixedCriteria', undefined],
      ['List', '=Lists!$A$1:$A$9'],
    ]) {
      const log = excel({
        'S!C1:C9.dataValidation.type': type,
        'S!C1:C9.dataValidation.rule': { list: { source } },
      });
      expect(await run([options])).toEqual({
        replies: [],
        failed: 'These cells have another kind of data validation, so they weren’t changed.',
      });
      expect(log).toEqual([]);
    }
    const { reply, log } = await done(options, { 'S!C1:C9.dataValidation.type': 'None' });
    expect([reply, log.length]).toEqual([{ list: null }, 2]);
  });

  it('leaves nothing behind of what can’t be finished', async () => {
    for (const [step, broken, gone] of [
      [
        { do: 'addTable', ...on, range: 'A1:B9', name: 'Taken' },
        '.name = "Taken"',
        'S.tables.getItem("1").convertToRange()',
      ],
      [
        {
          do: 'addRule',
          ...on,
          range: 'A1',
          rule: { when: { is: 'above', value: 1 }, bold: true },
        },
        '.cellValue.rule = ',
        'S!A1.conditionalFormats.getItem("1").delete()',
      ],
      [
        {
          ...{ do: 'addChart', ...on },
          chart: {
            ...{ type: 'column', title: 'Units', at: 'F2', width: 480, height: 288 },
            series: [{ values: 'S!B2:B9' }],
          },
        },
        '.setPosition(',
        'S.charts.getItem("Chart 1").delete()',
      ],
    ] as [Step, string, string][]) {
      const chart = 'S.charts.add("ColumnClustered", S!B2:B9, "Auto")';
      const log = excel(
        {
          ...{ [`${chart}.series.items`]: [], [`${chart}.name`]: 'Chart 1' },
          'S.tables.add("A1:B9", true).id': '1',
          'S!A1.conditionalFormats.add("CellValue").id': '1',
        },
        broken,
      );
      expect((await run([step])).failed).toBeTruthy();
      expect(log[log.length - 1]).toBe(gone);
    }
  });

  it('makes a chart of ranges wherever they stand', async () => {
    const add = 'S.charts.add("ColumnClustered", Data!C2:C9, "Auto")';
    const gone = { delete: vi.fn() };
    const { log, reply } = await done(
      {
        ...{ do: 'addChart', ...on },
        chart: {
          ...{ type: 'column', title: 'Units', labels: 'Data!A2:A9', at: 'F2' },
          series: [{ nameAt: 'Data!C1', values: 'Data!C2:C9' }],
          ...{ width: 480, height: 288 },
        },
      },
      {
        [`${add}.series.items`]: [gone],
        [`${add}.name`]: 'Chart 7',
        'Data!C1.text': [['Units sold']],
      },
    );
    expect(reply).toEqual({ name: 'Chart 7' });
    expect(gone.delete).toHaveBeenCalled();
    expect(log).toContain(`${add}.series.add("Units sold")`);
    expect(log).toContain(`${add}.series.add("Units sold").setXAxisValues(Data!A2:A9)`);
    expect(log).toContain(`${add}.legend.visible = false`);
    expect(log).toContain(`${add}.setPosition("F2")`);
  });

  it('keeps columns at least as wide as they were', async () => {
    const widths = [60, 700];
    let fitted = false;
    const format = (i: number) => ({
      load: () => undefined,
      get columnWidth() {
        return fitted ? [40, 700][i] : [48, 48][i];
      },
      set columnWidth(value: number) {
        widths[i] = value;
      },
    });
    const { reply } = await done(
      { do: 'width', ...on, range: 'A1:B9', to: 'fit' },
      {
        'S!A1:B9.getColumn(0)': { format: format(0) },
        'S!A1:B9.getColumn(1)': { format: format(1) },
        'S!A1:B9.format.autofitColumns': () => (fitted = true),
      },
    );
    expect(widths).toEqual([48, 330]);
    expect(reply.widths!.map((one) => Number(one.toFixed(2)))).toEqual([8.43, 8.43]);
  });

  it('stops at what Excel refuses, and says why', async () => {
    excel({}, 'B1.formulas');
    const write = (range: string): Step => ({ do: 'write', ...on, range, cells: [[1]] });
    expect(await run([write('A1'), write('B1'), write('C1')])).toEqual({
      replies: [{}],
      failed: 'The sheet is protected, so Excel didn’t allow this change.',
    });
  });
});

describe('a formula in R1C1 style', () => {
  it('counts from its own cell', () => {
    expect(inR1C1('=$D2>E$1', 2, 1)).toBe('=RC4>R1C[4]');
    expect(inR1C1('=COUNTIF($A:$A,A5)>SUM(1:2)', 5, 1)).toBe('=COUNTIF(C1:C1,RC)>SUM(R[-4]:R[-3])');
    expect(inR1C1('=\'My sheet\'!B3&"A1"', 1, 1)).toBe('=\'My sheet\'!R[2]C[1]&"A1"');
  });
});
