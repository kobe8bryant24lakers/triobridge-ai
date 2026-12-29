import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';

const source = (file) => readFileSync(new URL('../offline/mac/' + file, import.meta.url), 'utf8');
const clock = { now: () => Date.now() };
// As the build puts them together.
const excel = runInNewContext(
  source('office-mac.js') + '\n' + source('workbook-mac.js') + '\nexcel',
  {
    ObjC: { import() {} },
    Date: { now: () => clock.now() },
  },
);
/** Without the other realm's prototypes. */
const plain = (value) => JSON.parse(JSON.stringify(value));

const columnOf = (letters) =>
  [...letters].reduce((sum, one) => sum * 26 + one.charCodeAt(0) - 64, 0);
const lettersOf = (column) =>
  (column > 26 ? lettersOf(Math.floor((column - 1) / 26)) : '') +
  String.fromCharCode(65 + ((column - 1) % 26));
const ROWS = 40;
const COLUMNS = 12;

/** Something of Excel's scripting: what it has is asked for by a call and set by assignment. */
const scripted = (own, parts = {}) =>
  new Proxy(own, {
    get(_, key) {
      if (key in parts)
        return typeof parts[key] === 'function' && parts[key].part ? parts[key]() : parts[key];
      if (key in own) return () => (typeof own[key] === 'function' ? own[key]() : own[key]);
      if (key === 'exists') return () => true;
      if (typeof key === 'symbol' || key === 'then') return undefined;
      throw Error('Excel has no ' + String(key));
    },
    set(_, key, value) {
      const { set } = Object.getOwnPropertyDescriptor(own, key) ?? {};
      if (!(key in own)) throw Error('Excel has no ' + String(key));
      if (set) set.call(own, value);
      else own[key] = value;
      return true;
    },
  });
/** Elements such as sheets: by number, by name, and all of their names at once. */
const elements = (all, add) =>
  new Proxy([], {
    get(_, key) {
      if (key === 'length') return all().length;
      if (key === 'push') return (one) => add(one);
      if (key === 'byName')
        return (name) => {
          const found = all().find((one) => one.name() === name);
          return found ?? scripted({}, { exists: () => false });
        };
      if (typeof key === 'string' && /^\d+$/.test(key)) return all()[Number(key)];
      return () => all().map((one) => one[key]());
    },
  });

/** An Excel of cells in memory. It answers nothing (null) where cells differ. */
function office() {
  const log = [];
  const app = { front: 'Shop.xlsx', calculation: 'calculation automatic', alerts: true };
  const newCell = () => ({
    ...{ value: '', formula: '', number: 'General', bold: false, italic: false, wrap: false },
    ...{ underline: 'underline style none', color: [0, 0, 0], fill: null, size: 11, font: 'Aptos' },
    ...{ align: 'horizontal align general', lines: ['none', 'none', 'none', 'none'] },
  });
  function newSheet(name) {
    return {
      ...{ name, visible: 'sheet visible', locked: false, tables: [], charts: [], rules: [] },
      ...{ options: null, filter: null, hides: false, frozen: [0, 0] },
      cells: Array.from({ length: ROWS + 1 }, () => Array.from({ length: COLUMNS + 1 }, newCell)),
      widths: Array(COLUMNS + 1).fill(8.43),
    };
  }
  const book = { name: 'Shop.xlsx', full: '/qa/Shop.xlsx', front: 'Shops', readOnly: false };
  book.sheets = [newSheet('Shops'), newSheet('My notes')];
  book.selected = '$A$1:$B$2';
  const sheetNamed = (name) => book.sheets.find((one) => one.name === name);

  function rangeOn(sheet, address) {
    const [from, to = from] = address
      .replace(/\$/g, '')
      .split(':')
      .map((end) => /^([A-Z]*)(\d*)$/.exec(end));
    const area = {
      ...{ top: Number(from[2] || 1), bottom: Math.min(Number(to[2] || ROWS), 1048576) },
      ...{ left: from[1] ? columnOf(from[1]) : 1, right: to[1] ? columnOf(to[1]) : COLUMNS },
    };
    const { top, left, bottom, right } = area;
    const rows = Array.from({ length: bottom - top + 1 }, (_, r) =>
      Array.from(
        { length: right - left + 1 },
        (_, c) => sheet.cells[top + r]?.[left + c] ?? newCell(),
      ),
    );
    const all = rows.flat();
    const same = (of) => {
      const first = JSON.stringify(of(all[0]));
      return all.every((one) => JSON.stringify(of(one)) === first) ? of(all[0]) : null;
    };
    const table = (of) => (all.length === 1 ? of(all[0]) : rows.map((row) => row.map(of)));
    const uniform = (keys) =>
      Object.fromEntries(
        Object.entries(keys).map(([key, name]) => [
          key,
          {
            get: () => same((one) => one[name]),
            set: (value) => all.forEach((one) => (one[name] = value)),
          },
        ]),
      );
    const live = (accessors, parts) => {
      const own = {};
      for (const [key, { get, set }] of Object.entries(accessors))
        Object.defineProperty(own, key, { get, set, enumerable: true, configurable: true });
      return scripted(own, parts);
    };
    /** Each cell’s line at an edge: top, bottom, left, right. */
    const linesAt = (edge) =>
      rows.flatMap((row, r) =>
        row.flatMap((one, c) => [
          ...(edge === 'edge top' && r === 0 ? [[one, 0]] : []),
          ...(edge === 'edge bottom' && r === rows.length - 1 ? [[one, 1]] : []),
          ...(edge === 'edge left' && c === 0 ? [[one, 2]] : []),
          ...(edge === 'edge right' && c === row.length - 1 ? [[one, 3]] : []),
          ...(edge === 'inside horizontal' && r > 0 ? [[one, 0]] : []),
          ...(edge === 'inside horizontal' && r < rows.length - 1 ? [[one, 1]] : []),
          ...(edge === 'inside vertical' && c > 0 ? [[one, 2]] : []),
          ...(edge === 'inside vertical' && c < row.length - 1 ? [[one, 3]] : []),
        ]),
      );
    const border = (edge) => {
      const own = linesAt(edge);
      assert.ok(own.length, 'There is no ' + edge);
      const read = (of) => {
        const found = own.map(([one, at]) => JSON.stringify(of(one.lines[at])));
        return found.every((one) => one === found[0]) ? JSON.parse(found[0]) : null;
      };
      const write = (next) => own.forEach(([one, at]) => (one.lines[at] = next(one.lines[at])));
      const parts = (line) => line.split('|');
      return live({
        lineStyle: {
          get: () => read((line) => (line === 'none' ? 'line style none' : parts(line)[0])),
          set: (style) =>
            write((line) =>
              style === 'line style none'
                ? 'none'
                : [
                    style,
                    ...(line === 'none' ? ['border weight thin', '0,0,0'] : parts(line).slice(1)),
                  ].join('|'),
            ),
        },
        weight: {
          get: () => read((line) => parts(line)[1]),
          set: (weight) => write((line) => [parts(line)[0], weight, parts(line)[2]].join('|')),
        },
        color: {
          get: () => read((line) => parts(line)[2].split(',').map(Number)),
          set: (color) => write((line) => [...parts(line).slice(0, 2), color.join(',')].join('|')),
        },
      });
    };
    const name = () => {
      const [a, b] = [`$${lettersOf(left)}$${top}`, `$${lettersOf(right)}$${bottom}`];
      return a === b ? a : a + ':' + b;
    };
    const put = (value) => {
      const given = Array.isArray(value) ? value : [[value]];
      assert.deepEqual([given.length, given[0].length], [rows.length, rows[0].length]);
      if (given.flat().some((one) => String(one).startsWith('=BAD')))
        throw Error('Parameter error.');
      rows.forEach((row, r) =>
        row.forEach((one, c) => {
          const entry = given[r][c];
          const isFormula = typeof entry === 'string' && entry.startsWith('=');
          one.formula = isFormula ? entry : '';
          one.value = isFormula
            ? 1
            : typeof entry === 'string' && entry.startsWith("'")
              ? entry.slice(1)
              : entry;
        }),
      );
      log.push('write ' + name());
    };
    const range = live(
      {
        value2: { get: () => table((one) => one.value) },
        formula: { get: () => table((one) => one.formula || one.value), set: put },
        stringValue: { get: () => same((one) => one.shown ?? String(one.value)) },
        ...uniform({ numberFormat: 'number', horizontalAlignment: 'align', wrapText: 'wrap' }),
        columnWidth: {
          get: () => sheet.widths[left],
          set: (width) => (sheet.widths[left] = width),
        },
        leftPosition: { get: () => (left - 1) * 48 },
        top: { get: () => (top - 1) * 15 },
      },
      {
        fontObject: live(
          uniform({
            ...{ bold: 'bold', italic: 'italic', underline: 'underline', color: 'color' },
            ...{ fontSize: 'size', name: 'font' },
          }),
        ),
        interiorObject: live({
          pattern: {
            get: () => same((one) => (one.fill ? 'pattern solid' : 'pattern none')),
            set: () => all.forEach((one) => (one.fill = null)),
          },
          // Colors that are alike have the same number in the palette.
          colorIndex: {
            get: () => same((one) => (!one.fill ? 0 : one.fill.some(Boolean) ? 5 : 1)),
          },
          color: {
            get: () => same((one) => one.fill) ?? [0, 0, 0],
            set: (color) => all.forEach((one) => (one.fill = color)),
          },
        }),
        columns: {
          of: name,
          fit: () => {
            for (let c = left; c <= right; c++) sheet.widths[c] = c === 1 ? 5 : 90;
          },
        },
        formatConditions: elements(
          () => sheet.rules.filter((one) => one.on === name()).map((one) => one.rule),
          (given) => {
            const paint = { color: null, bold: null, fill: null };
            const rule = scripted(
              { name: '', ...given },
              {
                fontObject: scripted(paint),
                interiorObject: {
                  set color(value) {
                    paint.fill = value;
                  },
                },
              },
            );
            sheet.rules.push({ on: name(), rule, given, paint });
          },
        ),
        validation: Object.assign(
          scripted({
            validationType: () => {
              if (sheet.options === null) throw Error('Unknown error.');
              return 'validate list';
            },
            formula1: () => sheet.options,
          }),
        ),
      },
    );
    ranges.set(range, { sheet, name, area, border });
    validations.set(range.validation, sheet);
    return range;
  }
  const ranges = new Map();
  const validations = new Map();
  const holders = new Map();

  function sheetObject(sheet) {
    const byName = (address) => rangeOn(sheet, address);
    const tables = () => sheet.tables.map((table) => table.object);
    return Object.assign(
      scripted(
        Object.defineProperties(
          {},
          {
            name: {
              get: () => sheet.name,
              set: (name) => {
                if (book.front === sheet.name) book.front = name;
                sheet.name = name;
              },
              configurable: true,
              enumerable: true,
            },
            visible: { get: () => sheet.visible, configurable: true, enumerable: true },
            protectContents: { get: () => sheet.locked, configurable: true, enumerable: true },
            autofilterMode: {
              get: () => Boolean(sheet.filter),
              set: () => (sheet.filter = null),
              configurable: true,
              enumerable: true,
            },
            filterMode: { get: () => sheet.hides, configurable: true, enumerable: true },
          },
        ),
        {
          ranges: { byName },
          get usedRange() {
            let [bottom, right] = [1, 1];
            sheet.cells.forEach((row, r) =>
              row.forEach((one, c) => {
                if (one.value === '' && !one.formula) return;
                [bottom, right] = [Math.max(bottom, r), Math.max(right, c)];
              }),
            );
            return byName(`A1:${lettersOf(right)}${bottom}`);
          },
          autofilterObject: {
            get rangeObject() {
              return byName(sheet.filter);
            },
          },
          pivotTables: elements(() => []),
          listObjects: elements(tables, ({ rangeObject }) => {
            const { name } = ranges.get(rangeObject);
            let tableName = 'Table' + (sheet.tables.length + 1);
            const own = {
              ...{ tableStyle: 'none', total: false, showAutofilter: true },
              get name() {
                return tableName;
              },
              set name(value) {
                if (value === 'Taken') throw Error('Parameter error.');
                tableName = value;
              },
            };
            const table = { own, at: name() };
            table.object = scripted(own, {
              get rangeObject() {
                return byName(table.at);
              },
            });
            sheet.tables.push(table);
          }),
          chartObjects: elements(
            () => sheet.charts.map((chart) => chart.object),
            (given) => {
              const own = { name: 'Chart ' + (sheet.charts.length + 1) };
              const series = [{ name: 'Unasked' }];
              const chart = { chartType: '', hasTitle: false, hasLegend: false };
              const title = { caption: '' };
              const legend = { position: '' };
              const all = series.map((one) => scripted(one));
              const object = scripted(own, {
                chart: scripted(chart, {
                  chartTitle: scripted(title),
                  legendObject: scripted(legend),
                  seriesCollection: elements(
                    () => all,
                    (one) => {
                      if (String(one.seriesValues).includes('Gone'))
                        throw Error('Parameter error.');
                      series.push(one);
                      all.push(scripted(one));
                    },
                  ),
                }),
              });
              all.forEach((one) =>
                holders.set(one, () => {
                  all.splice(all.indexOf(one), 1);
                  series.shift();
                }),
              );
              holders.set(
                object,
                () => (sheet.charts = sheet.charts.filter((one) => one.object !== object)),
              );
              sheet.charts.push({ own, given, chart, title, legend, series, object });
            },
          ),
        },
      ),
    );
  }
  const objects = new Map();
  const objectOf = (sheet) => {
    if (!objects.has(sheet)) {
      objects.set(sheet, sheetObject(sheet));
      holders.set(objects.get(sheet), () => {
        assert.equal(app.alerts, false, 'Excel would ask first');
        book.sheets = book.sheets.filter((one) => one !== sheet);
      });
    }
    return objects.get(sheet);
  };
  const worksheets = elements(
    () => book.sheets.map(objectOf),
    ({ name }) => {
      if (sheetNamed(name)) throw Error('Parameter error.');
      book.sheets.push(newSheet(name));
      book.front = name;
    },
  );
  const names = [
    { name: 'Rates', references: '=Shops!$B$1:$B$3', visible: true },
    { name: '_hidden', references: '=Shops!$A$1', visible: false },
  ];
  const bookObject = scripted(
    {
      name: () => book.name,
      fullName: () => book.full,
      readOnly: () => book.readOnly,
      date1904: false,
    },
    {
      worksheets,
      sheets: worksheets,
      get activeSheet() {
        return objectOf(sheetNamed(book.front));
      },
      namedItems: elements(() => names.map((one) => scripted(one))),
    },
  );
  const other = scripted({ name: 'Other.xlsx', fullName: '/qa/Other.xlsx' });
  const shown = Object.defineProperties(
    {},
    {
      freezePanes: {
        get: () => sheetNamed(book.front).frozen.some(Boolean),
        set: (on) => {
          if (!on) sheetNamed(book.front).frozen = [0, 0];
          else sheetNamed(book.front).frozen = [split.row, split.column];
        },
        enumerable: true,
        configurable: true,
      },
      splitRow: {
        get: () => sheetNamed(book.front).frozen[0],
        set: (row) => (split.row = row),
        enumerable: true,
        configurable: true,
      },
      splitColumn: {
        get: () => sheetNamed(book.front).frozen[1],
        set: (column) => (split.column = column),
        enumerable: true,
        configurable: true,
      },
      scrollRow: { value: 1, writable: true, enumerable: true, configurable: true },
      scrollColumn: { value: 1, writable: true, enumerable: true, configurable: true },
    },
  );
  const split = { row: 0, column: 0 };
  const quiet = (range) => ranges.get(range);
  const a = {
    get activeWorkbook() {
      return app.front === 'Shop.xlsx' ? bookObject : app.front ? other : scripted({});
    },
    workbooks: elements(() => [bookObject, other]),
    calculation: () => app.calculation,
    get displayAlerts() {
      return () => app.alerts;
    },
    set displayAlerts(on) {
      app.alerts = on;
    },
    activeWindow: scripted(shown, {
      get rangeSelection() {
        return book.selected && { selected: book.selected };
      },
    }),
    activeCell: { cursor: true },
    getAddress: (range) => quiet(range)?.name() ?? range.selected.slice(),
    getBorder: (range, { whichBorder }) => quiet(range).border(whichBorder),
    insertIntoRange: (range, { shift }) => log.push(`insert ${quiet(range).name()} ${shift}`),
    deleteRange: (range, { shift }) => log.push(`delete ${quiet(range).name()} ${shift}`),
    sort: (range, { key1, order1, header, orientation }) =>
      log.push(
        `sort ${quiet(range).name()} by ${quiet(key1).name()} ${order1}, ${header}, ${orientation}`,
      ),
    autofit: (columns) => columns.fit(),
    goto: ({ reference }) => log.push('select ' + quiet(reference).name()),
    activateObject: (sheet) => (book.front = sheet.name()),
    convertFormula: ({ formulaToConvert, fromReferenceStyle, relativeTo }) =>
      fromReferenceStyle === 'A1'
        ? `R1C1(${formulaToConvert}@${quiet(relativeTo).name()})`
        : `${formulaToConvert}@${relativeTo.cursor ? 'cursor' : '?'}`,
    convertToRange: (object) => {
      const sheet = book.sheets.find((one) => one.tables.some((table) => table.object === object));
      const table = sheet.tables.find((one) => one.object === object);
      assert.equal(table.own.tableStyle, '', 'Its looks would stay');
      sheet.tables = sheet.tables.filter((one) => one !== table);
    },
    resize: (object, { range }) => {
      const sheet = book.sheets.find((one) => one.tables.some((table) => table.object === object));
      sheet.tables.find((one) => one.object === object).at = quiet(range).name();
    },
    addDataValidation: (validation, { type, alertStyle, formula1 }) => {
      assert.deepEqual([type, alertStyle], ['validate list', 'valid alert stop']);
      validations.get(validation).options = formula1;
    },
    autofilterRange: (range, { field, criteria1, operator, criteria2 } = {}) => {
      const { sheet, name } = quiet(range);
      sheet.filter = name();
      log.push(
        ['filter', name(), field, criteria1, operator, criteria2]
          .filter((one) => one !== undefined)
          .join(' '),
      );
    },
    showAllData: () => log.push('show all'),
    specialCells: (range, { type }) => {
      assert.equal(type, 'cell type all validation');
      if (!quiet(range).sheet.validated) throw Error('No cells were found.');
      return range;
    },
    delete: (object) => {
      if (validations.has(object)) validations.get(object).options = null;
      else if (holders.has(object)) holders.get(object)();
      else
        for (const sheet of book.sheets)
          sheet.rules = sheet.rules.filter((one) => one.rule !== object);
    },
    ...Object.fromEntries(
      ['Worksheet', 'ListObject', 'ChartObject', 'Series', 'FormatCondition'].map((name) => [
        name,
        (given) => ({ ...given }),
      ]),
    ),
  };
  const [shops, notes] = book.sheets;
  const cell = (address, sheet = shops) => {
    const [, letters, row] = /^([A-Z]+)(\d+)$/.exec(address);
    return sheet.cells[Number(row)][columnOf(letters)];
  };
  [
    ['Shop', 'Sales', 'Share'],
    ['Mitte', 1200, null],
    ['Nord', '0123', ''],
  ].forEach((row, r) => row.forEach((value, c) => (shops.cells[r + 1][c + 1].value = value)));
  Object.assign(cell('C2'), { formula: '=B2/B4', shown: '#DIV/0!' });
  for (const at of ['B2', 'B3']) cell(at).number = '#,##0';
  const ask = (request) => plain(excel(a, request) ?? null);
  const run = (...steps) => {
    const { replies, failed } = ask({ op: 'workbookRun', guard: '/qa/Shop.xlsx', steps });
    if (failed) throw Error(failed);
    return replies;
  };
  return { a, app, ask, book, cell, log, notes, run, shops };
}
const on = (range, more) => ({ sheet: 'Shops', range, ...more });

test('Mac Excel tells what is in the workbook', () => {
  const { ask, book, notes, run, shops } = office();
  run({ do: 'addTable', ...on('A1:C3', { name: 'Sales' }) });
  notes.locked = true;
  shops.frozen = [1, 0];
  assert.deepEqual(ask({ op: 'workbook' }), {
    guard: '/qa/Shop.xlsx',
    open: ['/qa/Shop.xlsx', '/qa/Other.xlsx'],
    info: {
      name: 'Shop.xlsx',
      sheets: [
        {
          ...{
            name: 'Shops',
            tables: [{ name: 'Sales', range: 'A1:C3', totals: false }],
            charts: [],
          },
          ...{ used: 'A1:C3', frozen: { rows: 1, columns: 0 } },
        },
        { name: 'My notes', tables: [], charts: [], locked: true },
      ],
      ...{ active: 'Shops', selected: ['A1:B2'], manual: false, since1904: false },
      names: [{ name: 'Rates', refers: '=Shops!$B$1:$B$3' }],
    },
  });
  shops.filter = '$A$1:$C$3';
  shops.hides = true;
  book.selected = '';
  const { info } = ask({ op: 'workbook' });
  assert.deepEqual(info.sheets[0].filter, { range: 'A1:C3', hides: true });
  assert.deepEqual(info.selected, []);
});

test('Mac Excel reads cells with their formulas, errors and formats', () => {
  const { cell, run } = office();
  assert.deepEqual(run({ do: 'cells', ...on('A1:C3') }), [
    {
      values: [
        ['Shop', 'Sales', 'Share'],
        ['Mitte', 1200, '#DIV/0!'],
        ['Nord', '0123', null],
      ],
      formulas: [[1, 2, '=B2/B4']],
      formats: [
        { range: 'A1:A3', code: 'General' },
        { range: 'B1', code: 'General' },
        { range: 'B2:B3', code: '#,##0' },
        { range: 'C1:C3', code: 'General' },
      ],
    },
  ]);
  // In a narrow column nothing shows of it.
  cell('C2').shown = '###';
  assert.deepEqual(run({ do: 'cells', ...on('C2') })[0].values, [['#VALUE!']]);
  assert.deepEqual(run({ do: 'cells', ...on('B2') }), [
    { values: [[1200]], formulas: [], formats: [{ range: 'B2', code: '#,##0' }] },
  ]);
});

test('Mac Excel writes what is given, and leaves the rest', () => {
  const { cell, log, run } = office();
  run({
    do: 'write',
    ...on('A2:B4'),
    cells: [
      [null, 5],
      [null, null],
      ['=B2', "'007"],
    ],
  });
  assert.deepEqual(log, ['write $A$4', 'write $B$2', 'write $B$4']);
  assert.deepEqual([cell('A2').value, cell('B2').value, cell('B4').value], ['Mitte', 5, '007']);
  run({
    do: 'write',
    ...on('A5:B6'),
    cells: [
      [1, 2],
      [true, ''],
    ],
  });
  assert.equal(log.at(-1), 'write $A$5:$B$6');
});

test('Mac Excel tells looks block by block, and sets them', () => {
  const { cell, run } = office();
  const look = {
    ...{ number: '@', bold: true, underline: true, color: '#C00000', fill: '#E9EEF8', size: 12 },
    ...{
      align: 'center',
      wrap: true,
      font: 'Arial',
      lines: { bottom: 'medium #2447A8', rows: 'thin #000000' },
    },
  };
  run({ do: 'style', ...on('A1:C1'), look });
  const block = (range, bold) => ({
    range,
    look: bold
      ? { bold, color: '#C00000', fill: '#E9EEF8', align: 'center' }
      : { bold, color: '#000000', fill: 'none', align: 'general' },
  });
  assert.deepEqual(
    run({ do: 'looks', ...on('A1:B2'), keys: ['bold', 'color', 'fill', 'align'] })[0].blocks,
    [block('A1', true), block('A2', false), block('B1', true), block('B2', false)],
  );
  assert.deepEqual(
    run({ do: 'looks', ...on('A1'), keys: ['lines', 'underline', 'size', 'font', 'wrap'] })[0]
      .blocks,
    [
      {
        range: 'A1',
        look: {
          lines: { top: 'none', bottom: 'medium #2447A8', left: 'none', right: 'none' },
          ...{ underline: true, size: 12, font: 'Arial', wrap: true },
        },
      },
    ],
  );
  // Colors that are alike are two.
  cell('A5').fill = [0, 0, 200];
  cell('B5').fill = [0, 0, 201];
  assert.equal(run({ do: 'looks', ...on('A5:B5'), keys: ['fill'] })[0].blocks.length, 2);
  run({ do: 'likewise', ...on('A9:C9', { from: 'A1:C1' }) });
  assert.deepEqual([cell('C9').bold, cell('C9').number, cell('C9').value], [true, '@', '']);
  assert.equal(cell('B9').lines[1], 'continuous|border weight medium|36,71,168');
  run({
    do: 'style',
    ...on('A9'),
    look: { fill: 'none', underline: false, lines: { bottom: 'none' } },
  });
  assert.deepEqual(
    [cell('A9').fill, cell('A9').underline, cell('A9').lines[1]],
    [null, 'underline style none', 'none'],
  );
});

test('Mac Excel tells an outline as one', () => {
  const { cell, run } = office();
  const box = 'medium #000000';
  const lines = {
    top: box,
    bottom: box,
    left: box,
    right: box,
    rows: 'thin #BFBFBF',
    columns: 'none',
  };
  run({ do: 'style', ...on('E2:F4'), look: { lines } });
  assert.deepEqual(run({ do: 'looks', ...on('E2:F4'), keys: ['lines'] })[0].blocks, [
    { range: 'E2:F4', look: { lines } },
  ]);
  run({ do: 'likewise', ...on('H6:I8', { from: 'E2:F4' }) });
  assert.deepEqual(cell('H6').lines, [
    'continuous|border weight medium|0,0,0',
    'continuous|border weight thin|191,191,191',
    'continuous|border weight medium|0,0,0',
    'none',
  ]);
});

test('Mac Excel makes columns wide enough, and as they were', () => {
  const { run, shops } = office();
  assert.deepEqual(run({ do: 'width', ...on('A1:B9'), to: 'fit' }), [{ widths: [8.43, 8.43] }]);
  assert.deepEqual(shops.widths.slice(1, 3), [8.43, 60]);
  run({ do: 'width', ...on('B1'), to: [8.43] });
  assert.equal(shops.widths[2], 8.43);
});

test('Mac Excel moves lines and sorts rows', () => {
  const { log, run } = office();
  run(
    { do: 'insert', ...on('3:4', { move: 'down' }) },
    { do: 'delete', ...on('B:B', { move: 'left' }) },
    {
      do: 'sort',
      ...on('A2:C9'),
      by: [
        { column: 0, down: false },
        { column: 1, down: true },
      ],
    },
    { do: 'select', ...on('A2') },
  );
  assert.deepEqual(log, [
    'insert $A$3:$L$4 shift down',
    'delete $B$1:$B$40 shift to left',
    'sort $A$2:$C$9 by $B$2:$B$9 sort descending, header no, sort columns',
    'sort $A$2:$C$9 by $A$2:$A$9 sort ascending, header no, sort columns',
    'select $A$2',
  ]);
});

test('Mac Excel adds sheets and tables, and takes them away', () => {
  const { app, ask, book, run, shops } = office();
  assert.deepEqual(run({ do: 'addTable', ...on('A1:C3') }), [{ name: 'Table1' }]);
  assert.equal(shops.tables[0].own.tableStyle, 'TableStyleMedium2');
  run({ do: 'resizeTable', ...on('A1:D3', { name: 'Table1' }) });
  assert.equal(shops.tables[0].at, '$A$1:$D$3');
  run({ do: 'totals', sheet: 'Shops', name: 'Table1', on: true });
  assert.equal(shops.tables[0].own.total, true);
  run({ do: 'totals', sheet: 'Shops', name: 'Table1', on: false });
  assert.equal(shops.tables[0].own.total, false);
  run({ do: 'removeTable', sheet: 'Shops', name: 'Table1' });
  assert.deepEqual(shops.tables, []);
  // One that can't have its name isn't left behind.
  const taken = { do: 'addTable', ...on('A1:C3', { name: 'Taken' }) };
  assert.ok(ask({ op: 'workbookRun', guard: '/qa/Shop.xlsx', steps: [taken] }).failed);
  assert.deepEqual(shops.tables, []);
  assert.deepEqual(run({ do: 'addSheet', name: 'Budget' }), [{ name: 'Budget' }]);
  assert.equal(book.front, 'Shops');
  run({ do: 'renameSheet', name: 'My notes', to: 'Notes' }, { do: 'removeSheet', name: 'Budget' });
  assert.deepEqual([book.sheets.map(({ name }) => name), app.alerts], [['Shops', 'Notes'], true]);
  const { failed } = ask({
    ...{ op: 'workbookRun', guard: '/qa/Shop.xlsx' },
    steps: [{ do: 'addSheet', name: 'Notes' }],
  });
  assert.equal(failed, 'Excel 没有接受这项改动。');
});

test('Mac Excel colors cells by rules that say when', () => {
  const { run, shops } = office();
  const rule = (range, when, more) => ({ do: 'addRule', ...on(range), rule: { when, ...more } });
  assert.deepEqual(
    run(
      rule('B2:B9', { is: 'below', value: 0 }, { color: '#C00000' }),
      rule('B2:B9', { is: 'equal', value: 'a"b' }, { bold: true }),
      rule('B2:B9', { is: 'between', from: 1, to: 2.5 }, { fill: '#FFF2CC' }),
      rule('B2:B9', { is: 'containing', text: 'late' }, { fill: '#FFF2CC' }),
      rule('B2:B9', { is: 'duplicate' }, { bold: true }),
      rule('B2:B9', { is: 'largest', count: 3 }, { bold: true }),
      rule('A2:B9', { is: 'formula', formula: '=$D2>0' }, { bold: true }),
    ).map(({ name }) => name),
    ['type cell value', 'type cell value', 'type cell value', ...Array(4).fill('type expression')],
  );
  assert.deepEqual(
    shops.rules.map(({ given: { conditionOperator = '', formula1, formula2 = '' } }) =>
      `${conditionOperator} ${formula1} ${formula2}`.trim(),
    ),
    [
      'operator less =0',
      'operator equal ="a""b"',
      'operator between =1 =2.5',
      'R1C1(=ISNUMBER(SEARCH("late",B2))@$B$2)@cursor',
      'R1C1(=AND(B2<>"",COUNTIF($B$2:$B$9,B2)>1)@$B$2)@cursor',
      'R1C1(=AND(ISNUMBER(B2),B2>=LARGE($B$2:$B$9,MIN(3,COUNT($B$2:$B$9))))@$B$2)@cursor',
      'R1C1(=$D2>0@$A$2)@cursor',
    ],
  );
  assert.deepEqual(plain(shops.rules[0].paint), { color: [192, 0, 0], bold: null, fill: null });
  assert.deepEqual(plain(shops.rules[2].paint.fill), [255, 242, 204]);
  run({ do: 'removeRule', ...on('B2:B9', { id: 'type cell value' }) });
  assert.deepEqual(
    shops.rules.slice(0, 3).map(({ given }) => given.formula1.slice(0, 5)),
    ['=0', '="a""', 'R1C1('],
  );
});

test('Mac Excel offers choices, and leaves other validations alone', () => {
  const { ask, run, shops } = office();
  assert.deepEqual(run({ do: 'options', ...on('C2:C9', { list: ['x', 'y'] }) }), [{ list: null }]);
  assert.equal(shops.options, 'x,y');
  assert.deepEqual(run({ do: 'options', ...on('C2:C9', { list: null }) }), [{ list: ['x', 'y'] }]);
  shops.validated = true;
  shops.options = null;
  const other = { do: 'options', ...on('C2:C9', { list: ['x'] }) };
  const mixed = ask({ op: 'workbookRun', guard: '/qa/Shop.xlsx', steps: [other] });
  assert.match(mixed.failed, /数据验证/);
  assert.equal(shops.options, null);
  shops.options = '=Lists!A1:A9';
  const step = { do: 'options', ...on('C2:C9', { list: ['x'] }) };
  const { failed } = ask({ op: 'workbookRun', guard: '/qa/Shop.xlsx', steps: [step] });
  assert.match(failed, /数据验证/);
  assert.equal(shops.options, '=Lists!A1:A9');
});

test('Mac Excel freezes lines of a sheet that isn’t in front', () => {
  const { book, notes, run } = office();
  notes.frozen = [2, 0];
  assert.deepEqual(run({ do: 'freeze', sheet: 'My notes', rows: 0, columns: 1 }), [
    { frozen: { rows: 2, columns: 0 } },
  ]);
  assert.deepEqual([notes.frozen, book.front], [[0, 1], 'Shops']);
});

test('Mac Excel filters rows, in a table by the filter it has', () => {
  const { log, run, shops } = office();
  const by = [
    { column: 0, values: ['Mitte', ''] },
    { column: 1, meets: ['>=1', '<9'] },
  ];
  assert.deepEqual(run({ do: 'filter', ...on('A1:C9'), by }), [{ range: null }]);
  assert.deepEqual(log, [
    'filter $A$1:$C$9',
    'filter $A$1:$C$9 1 Mitte,= filter by value',
    'filter $A$1:$C$9 2 >=1 autofilter and <9',
  ]);
  shops.hides = true;
  assert.deepEqual(run({ do: 'filter', ...on(null) }), [{ range: 'A1:C9' }]);
  assert.deepEqual([shops.filter, log.at(-1)], [null, 'show all']);
  shops.hides = false;
  run({ do: 'addTable', ...on('A1:C3') });
  assert.deepEqual(run({ do: 'filter', ...on('A1:C3') }), [{ range: 'A1:C3' }]);
  assert.equal(shops.filter, null);
});

test('Mac Excel makes a chart of its ranges and nothing else', () => {
  const { ask, run, shops } = office();
  const chart = {
    ...{ type: 'line', title: 'Sales', labels: 'Shops!A2:A3', at: 'E2', width: 480, height: 288 },
    series: [
      { nameAt: 'Shops!B1', values: 'Shops!B2:B3' },
      { name: 'Notes', values: "'My notes'!B2:B3" },
    ],
  };
  assert.deepEqual(run({ do: 'addChart', sheet: 'Shops', chart }), [{ name: 'Chart 1' }]);
  const [own] = shops.charts;
  assert.deepEqual(own.given, { leftPosition: 192, top: 15, width: 480, height: 288 });
  assert.deepEqual(own.series, [
    { name: '=Shops!$B$1', seriesValues: '=Shops!$B$2:$B$3', xvalues: '=Shops!$A$2:$A$3' },
    { name: 'Notes', seriesValues: "='My notes'!$B$2:$B$3", xvalues: '=Shops!$A$2:$A$3' },
  ]);
  assert.deepEqual(
    [own.chart, own.title.caption, own.legend.position],
    [
      { chartType: 'line chart', hasTitle: true, hasLegend: true },
      ...['Sales', 'legend position bottom'],
    ],
  );
  assert.deepEqual(run({ do: 'changeChart', sheet: 'Shops', name: 'Chart 1', type: 'bar' }), [
    { chart: { title: 'Sales', type: 'line' } },
  ]);
  assert.deepEqual([own.chart.chartType, own.title.caption], ['bar clustered', 'Sales']);
  assert.deepEqual(ask({ op: 'workbook' }).info.sheets[0].charts, [
    { name: 'Chart 1', title: 'Sales', type: 'bar' },
  ]);
  // One that can't be made leaves nothing behind.
  const step = {
    do: 'addChart',
    sheet: 'Shops',
    chart: { ...chart, series: [{ values: 'Gone!A1:A2' }] },
  };
  assert.ok(ask({ op: 'workbookRun', guard: '/qa/Shop.xlsx', steps: [step] }).failed);
  run({ do: 'removeChart', sheet: 'Shops', name: 'Chart 1' });
  assert.deepEqual(shops.charts, []);
});

test('Mac Excel stops at what is refused, and changes no other workbook', () => {
  const { app, ask, book, log } = office();
  const write = (range, value) => ({ do: 'write', ...on(range), cells: [[value]] });
  const steps = [write('D1', 1), write('D2', '=BAD('), write('D3', 1)];
  const request = { op: 'workbookRun', guard: '/qa/Shop.xlsx', steps };
  assert.deepEqual(ask(request), { replies: [{}], failed: 'Excel 没有接受这项改动。' });
  assert.deepEqual(log, ['write $D$1']);
  book.readOnly = true;
  assert.throws(() => ask(request), /只读/);
  const reading = { ...request, steps: [{ do: 'cells', ...on('A1') }] };
  assert.equal(ask(reading).replies.length, 1);
  app.front = 'Other.xlsx';
  assert.throws(() => ask(reading), /另一个工作簿/);
  app.front = '';
  assert.throws(() => ask({ op: 'workbook' }), /先在 Excel 中打开/);
});

test('Mac Excel stops in time, and gives back what is left', () => {
  const { ask, cell } = office();
  const steps = Array.from({ length: 3 }, () => ({ do: 'cells', ...on('A1:B2') }));
  const request = { op: 'workbookRun', guard: '/qa/Shop.xlsx', steps };
  let time = 0;
  clock.now = () => (time += 15000);
  try {
    const { replies, failed } = ask(request);
    assert.equal(failed, null);
    assert.deepEqual([replies.length, replies[0].rest], [1, ['B1:B2']]);
    assert.deepEqual(replies[0].formats, [{ range: 'A1:A2', code: 'General' }]);
  } finally {
    clock.now = () => Date.now();
  }
  cell('A1').value = '字'.repeat(600000);
  assert.equal(ask(request).replies.length, 1);
  cell('A1').value = '字'.repeat(1400000);
  assert.deepEqual(ask(request).replies, [{ long: true }]);
});
