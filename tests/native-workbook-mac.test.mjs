import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';

const source = (file) => readFileSync(new URL('../offline/mac/' + file, import.meta.url), 'utf8');
const clock = { now: () => Date.now() };
// As the build puts them together.
// What an AppleScript piece asks of the Excel that a test is about.
const script = { run: null };
const excel = runInNewContext(
  source('office-mac.js') + '\n' + source('workbook-mac.js') + '\nexcel',
  {
    ObjC: { import() {} },
    Date: { now: () => clock.now() },
    Application: {
      currentApplication: () => ({
        includeStandardAdditions: false,
        runScript(text, { withParameters }) {
          assert.equal(this.includeStandardAdditions, true);
          return script.run(text, withParameters);
        },
      }),
    },
  },
);
/** Without the other realm's prototypes. */
const plain = (value) => JSON.parse(JSON.stringify(value));

const columnOf = (letters) =>
  [...letters].reduce((sum, one) => sum * 26 + one.charCodeAt(0) - 64, 0);
const lettersOf = (column) =>
  (column > 26 ? lettersOf(Math.floor((column - 1) / 26)) : '') +
  String.fromCharCode(65 + ((column - 1) % 26));
const ROWS = 140;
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
// Excel 16.115 refuses these whatever they are given, and does the same for AppleScript.
const refused = () => {
  throw Error('Parameter error.');
};
/** Elements such as sheets: by number, by name, and all of their names at once. */
const elements = (all) =>
  new Proxy([], {
    get(_, key) {
      if (key === 'length') return all().length;
      if (key === 'push' || key === 'end') return refused();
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
  app.habits = { automaticallyExpandTablesAsIType: true, automaticallyFillFormulas: true };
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

  const rangeName = ({ top, left, bottom, right }) => {
    const [a, b] = [`$${lettersOf(left)}$${top}`, `$${lettersOf(right)}$${bottom}`];
    return a === b ? a : a + ':' + b;
  };
  const byAddress = (sheet, address) => rangeOn(sheet, address);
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
    /**
     * What can only be set, several at once. Of cells that differ Excel says that they aren’t bold,
     * aren’t italic and don’t wrap, and it tells the lines of the last one: it isn’t to be asked.
     */
    const paints = (keys) => ({
      get: () => assert.fail('Excel tells that wrongly of cells that differ'),
      set: (given) => {
        log.push('paint ' + name() + ' ' + Object.keys(given).join(' '));
        for (const [key, value] of Object.entries(given)) {
          assert.ok(keys[key], 'Excel has no ' + key);
          all.forEach((one) => (one[keys[key]] = value));
        }
      },
    });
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
      return live({
        properties: {
          get: () => assert.fail('Excel tells only the line of the last cell'),
          set: ({ lineStyle, weight = 'border weight thick', color = [0, 0, 0] }) => {
            const line = [lineStyle, weight, color.join(',')].join('|');
            own.forEach(
              ([one, at]) => (one.lines[at] = lineStyle === 'line style none' ? 'none' : line),
            );
          },
        },
      });
    };
    const name = () => rangeName(area);
    const put = (value) => {
      const given = Array.isArray(value) ? value : rows.map((row) => row.map(() => value));
      assert.deepEqual([given.length, given[0].length], [rows.length, rows[0].length]);
      if (given.flat().some((one) => String(one).startsWith('=BAD')))
        throw Error('Parameter error.');
      rows.forEach((row, r) =>
        row.forEach((one, c) => {
          const entry = given[r][c];
          assert.ok(!one.stays, 'Nobody may touch this one');
          const isFormula = typeof entry === 'string' && entry.startsWith('=');
          one.formula = isFormula ? entry : '';
          one.value = isFormula
            ? 1
            : typeof entry === 'string' && entry.startsWith("'")
              ? entry.slice(1)
              : typeof entry === 'string' && entry !== '' && !Number.isNaN(Number(entry))
                ? Number(entry)
                : entry;
        }),
      );
      log.push('write ' + name());
      // Excel lets a table grow over what is written right next to it.
      if (app.habits.automaticallyExpandTablesAsIType)
        for (const table of sheet.tables) {
          const { area: own } = ranges.get(byAddress(sheet, table.at));
          if (top === own.bottom + 1 && left <= own.right && right >= own.left)
            table.at = rangeName({ ...own, bottom });
          else if (left === own.right + 1 && top <= own.bottom && bottom >= own.top)
            table.at = rangeName({ ...own, right });
        }
    };
    const wordsOf = ({ formula, shown, spilled, value }) =>
      spilled
        ? ''
        : formula || shown || String(value).replace(/^(?:true|false)$/, (one) => one.toUpperCase());
    const said = { get: () => table(wordsOf), set: put };
    const range = live(
      {
        value2: { get: () => table((one) => one.value) },
        // In the older way a formula never fills several cells: =UNIQUE(A1:A9) becomes =@UNIQUE(A1:A9).
        ...(app.old ? { formula: said } : { formula2: said }),
        properties: paints({
          ...{ numberFormat: 'number', horizontalAlignment: 'align', wrapText: 'wrap' },
        }),
        // Only asked of single cells, for what a format is called there.
        numberFormat: {
          get: () => same((one) => one.number),
          set: (code) => all.forEach((one) => (one.number = code)),
        },
        columnWidth: {
          get: () => assert.fail('all columns tell it at once'),
          set: (width) => {
            log.push('width ' + name());
            sheet.widths[left] = width;
          },
        },
        leftPosition: { get: () => (left - 1) * 48 },
        top: { get: () => (top - 1) * 15 },
      },
      {
        fontObject: live({
          properties: paints({
            ...{ bold: 'bold', italic: 'italic', underline: 'underline', color: 'color' },
            ...{ fontSize: 'size', name: 'font' },
          }),
        }),
        interiorObject: live({
          pattern: {
            get: () => assert.fail('the XML tells it'),
            set: () => all.forEach((one) => (one.fill = null)),
          },
          color: {
            get: () => assert.fail('the XML tells it'),
            set: (color) => all.forEach((one) => (one.fill = color)),
          },
        }),
        columns: {
          columnWidth: () => sheet.widths.slice(left, right + 1),
          fit: () => {
            for (let c = left; c <= right; c++) sheet.widths[c] = c === 1 ? 5 : 90;
          },
        },
        formatConditions: elements(() =>
          sheet.rules.filter((one) => one.on === name()).map((one) => one.rule),
        ),
        validation: scripted({
          // Nothing, for cells without any and for cells that differ.
          validationType: () => (sheet.options === null ? null : 'validate list'),
          formula1: () => sheet.options,
        }),
      },
    );
    ranges.set(range, { sheet, name, area, border });
    gone.set(range.validation, () => (sheet.options = null));
    validations.set(range.validation, sheet);
    makers.set(range, {
      formatCondition: (given) => {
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
        gone.set(rule, () => (sheet.rules = sheet.rules.filter((one) => one.rule !== rule)));
        return rule;
      },
    });
    return range;
  }
  const ranges = new Map();
  const validations = new Map();
  /** How something is made in what holds it, and how it goes. */
  const makers = new Map();
  const gone = new Map();

  function sheetObject(sheet) {
    const byName = (address) => {
      if (!address.includes(',')) return rangeOn(sheet, address);
      // Several at once get the same, and can be named in so many letters.
      assert.ok(address.length < 256, 'Too long for Excel');
      const set = (value) => {
        log.push('write ' + address.split(',').length + ' at once');
        const written = log.length;
        for (const one of address.split(',')) rangeOn(sheet, one).formula2 = value;
        log.length = written;
      };
      return scripted(
        Object.defineProperty({}, 'formula2', { set, get: refused, enumerable: true }),
      );
    };
    const own = Object.assign(
      scripted(
        Object.defineProperties(
          {},
          {
            name: {
              get: () => sheet.name,
              set: (name) => {
                if (sheetNamed(name)) throw Error('Message not understood.');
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
            if (app.used) return byName(app.used);
            // Excel counts cells that only look like something, too.
            const plain = JSON.stringify({ ...newCell(), value: 0 });
            let [bottom, right] = [1, 1];
            sheet.cells.forEach((row, r) =>
              row.forEach((one, c) => {
                if (one.value === '' && JSON.stringify({ ...one, value: 0 }) === plain) return;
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
          listObjects: elements(() => sheet.tables.map((table) => table.object)),
          chartObjects: elements(() => sheet.charts.map((chart) => chart.object)),
        },
      ),
    );
    makers.set(own, {
      listObject: ({ rangeObject }) => {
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
        return table.object;
      },
      chartObject: (given) => {
        const own = { name: 'Chart ' + (sheet.charts.length + 1) };
        const chart = { chartType: '', hasTitle: false, hasLegend: false };
        const title = { caption: '' };
        const legend = { position: '' };
        const series = [];
        const lines = [];
        const inside = scripted(chart, {
          chartTitle: scripted(title),
          legendObject: scripted(legend),
          seriesCollection: elements(() => lines),
        });
        const add = (one) => {
          if (String(one['series values']).includes('Gone')) refused();
          const line = scripted(one);
          series.push(one);
          lines.push(line);
          gone.set(line, () => {
            series.splice(lines.indexOf(line), 1);
            lines.splice(lines.indexOf(line), 1);
          });
        };
        add({ name: 'Unasked' });
        makers.set(inside, { series: add });
        const object = scripted(own, { chart: inside });
        gone.set(
          object,
          () => (sheet.charts = sheet.charts.filter((one) => one.object !== object)),
        );
        sheet.charts.push({ own, given, chart, title, legend, series, object });
        return object;
      },
    });
    return own;
  }
  const objects = new Map();
  const objectOf = (sheet) => {
    if (!objects.has(sheet)) {
      objects.set(sheet, sheetObject(sheet));
      gone.set(objects.get(sheet), () => {
        assert.equal(app.alerts, false, 'Excel would ask first');
        const [at] = [
          book.sheets.indexOf(sheet),
          book.sheets.splice(book.sheets.indexOf(sheet), 1),
        ];
        if (book.front === sheet.name) book.front = book.sheets[Math.max(0, at - 1)].name;
      });
    }
    return objects.get(sheet);
  };
  const worksheets = elements(() => book.sheets.map(objectOf));
  /** The XML of a range, as Excel 16.115 writes it: large numbers wrong, and no size when it is 10. */
  function xmlOf({ sheet, area }) {
    const ids = [];
    const escaped = (text) =>
      String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
    const hex = (rgb) =>
      '#' +
      rgb
        .map((part) => part.toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase();
    const named = {
      '0.00': 'Fixed',
      '#,##0.00': 'Standard',
      '0.00%': 'Percent',
      'm/d/yy': 'Short Date',
    };
    const styleOf = (one) => {
      const [, side = ''] = /align (left|center|right)$/.exec(one.align) ?? [];
      const weights = { thin: 1, medium: 2, thick: 3 };
      const lines = one.lines.flatMap((line, at) => {
        if (line === 'none') return [];
        const [style, weight, color] = line.split('|');
        const position = ['Top', 'Bottom', 'Left', 'Right'][at];
        return `<Border ss:Position="${position}" ss:LineStyle="${style[0].toUpperCase()}${style.slice(1)}" ss:Weight="${weights[weight.slice(14)]}"\r\n     ss:Color="${hex(color.split(',').map(Number))}"/>`;
      });
      const plain = newCell();
      const ofFont = ['bold', 'italic', 'underline', 'color', 'size', 'font'];
      const xml = [
        side || one.wrap
          ? `<Alignment${side && ` ss:Horizontal="${side[0].toUpperCase()}${side.slice(1)}"`} ss:Vertical="Bottom"${one.wrap ? ' ss:WrapText="1"' : ''}/>`
          : '',
        lines.length ? `<Borders>${lines.join('')}</Borders>` : '',
        ofFont.some((key) => JSON.stringify(one[key]) !== JSON.stringify(plain[key]))
          ? `<Font ss:FontName="${one.font}"${one.size === 10 ? '' : ` ss:Size="${one.size}"`} ss:Color="${hex(one.color)}"${one.bold ? ' ss:Bold="1"' : ''}${one.italic ? ' ss:Italic="1"' : ''}${one.underline.endsWith('none') ? '' : ' ss:Underline="Single"'}/>`
          : '',
        one.fill ? `<Interior ss:Color="${hex(one.fill)}" ss:Pattern="Solid"/>` : '',
        one.number === 'General'
          ? ''
          : `<NumberFormat ss:Format="${escaped(named[one.number] ?? one.number.replace(/[- ]/g, '\\$&'))}"/>`,
      ].join('');
      if (!xml) return '';
      if (!ids.includes(xml)) ids.push(xml);
      return ` ss:StyleID="s${62 + ids.indexOf(xml)}"`;
    };
    const rows = [];
    let lastRow = 0;
    for (let row = area.top; row <= Math.min(area.bottom, ROWS); row++) {
      const cells = [];
      let last = 0;
      for (let column = area.left; column <= Math.min(area.right, COLUMNS); column++) {
        const one = sheet.cells[row][column];
        const style = styleOf(one);
        if (one.value === '' && !one.formula && !style) continue;
        const at = column - area.left + 1;
        const formula = one.formula ? ` ss:Formula="${escaped(one.formula)}"` : '';
        const [type, data] = one.shown
          ? ['Error', one.shown]
          : typeof one.value === 'number'
            ? ['Number', one.value | 0]
            : ['String', escaped(one.value)];
        const text = one.rich
          ? `<ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>${data}</B></ss:Data>`
          : `<Data ss:Type="${type}">${data}</Data>`;
        cells.push(
          `<Cell${at === last + 1 ? '' : ` ss:Index="${at}"`}${style}${formula}${one.value === '' && !one.formula ? '/>' : `>${text}</Cell>`}`,
        );
        last = at;
      }
      if (!cells.length) continue;
      const at = row - area.top + 1;
      rows.push(
        `<Row${at === lastRow + 1 ? '' : ` ss:Index="${at}"`}>\r\n${cells.join('\r\n')}</Row>`,
      );
      lastRow = at;
    }
    const own =
      '<Alignment ss:Vertical="Bottom"/><Borders/><Font ss:FontName="Aptos" ss:Size="11"\r\n    ss:Color="#000000"/><Interior/><NumberFormat/>';
    return `<?xml version="1.0"?><Workbook><Styles><Style ss:ID="Default" ss:Name="Normal">${own}</Style>${ids.map((xml, i) => `<Style ss:ID="s${62 + i}">${xml}</Style>`).join('')}</Styles><Worksheet ss:Name="${escaped(sheet.name)}"><Table>${rows.join('\r\n')}</Table><WorksheetOptions><Panes><Pane><ActiveRow>3</ActiveRow></Pane></Panes></WorksheetOptions></Worksheet></Workbook>`;
  }
  let made = 2;
  const putSheet = (at) => {
    const sheet = newSheet('Sheet' + ++made);
    book.sheets.splice(at, 0, sheet);
    // Excel goes to it.
    book.front = sheet.name;
  };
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
  script.run = (text, given) => {
    const [, names, line] =
      /^on run \{(.*)\}\ntell application "Microsoft Excel"\n(.*)\nend tell\nend run$/.exec(text);
    const own = Object.fromEntries(names.split(', ').map((name, i) => [name, given[i]]));
    if (line === 'delete what') return gone.get(own.what)();
    if (line === 'make new worksheet at end of what') return putSheet(book.sheets.length);
    if (line === 'make new worksheet at after what')
      return putSheet(book.sheets.findIndex((one) => objectOf(one) === own.what) + 1);
    const [, properties] = /^tell what to make new series at end with properties \{(.*)\}$/.exec(
      line,
    );
    return makers
      .get(own.what)
      .series(
        Object.fromEntries(
          properties.split(', ').map((one) => [one.split(':')[0], own[one.split(':')[1]]]),
        ),
      );
  };
  const a = {
    get activeWorkbook() {
      return app.front === 'Shop.xlsx' ? bookObject : app.front ? other : scripted({});
    },
    workbooks: elements(() => [bookObject, other]),
    calculation: () => app.calculation,
    autocorrectObject: scripted(app.habits),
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
    getInternational: ({ dataType }) => (dataType === 'currency_code' ? '¥' : refused()),
    find: (range, { what, lookIn, lookAt, searchOrder, searchDirection }) => {
      assert.deepEqual([what, lookIn, lookAt], ['*', 'formulas', 'part']);
      const found = app.found[searchDirection.replace('search ', '') + ' ' + searchOrder];
      return found ? { selected: found } : refused();
    },
    getXMLValue: (range) => app.xml ?? xmlOf(quiet(range)),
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
    delete: refused,
    // Only by the names that scripting has for them: 'listObject', not 'list object'.
    make: ({ new: kind, at, withProperties }) =>
      kind !== 'series' && makers.get(at)?.[kind]
        ? makers.get(at)[kind](withProperties)
        : refused(),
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
      ...{ currency: '¥', wholeSizes: true },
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

test('Mac Excel tells where the contents are, and not what only looks like something', () => {
  const { app, ask, cell, notes } = office();
  const used = () => ask({ op: 'workbook' }).info.sheets.map((sheet) => sheet.used ?? null);
  cell('D28').bold = true;
  cell('A30').fill = [0, 0, 0];
  cell('C5', notes).value = 'x';
  cell('E9', notes).formula = '=1';
  cell('J20', notes).number = '@';
  assert.deepEqual(used(), ['A1:C3', 'C5:E9']);
  for (const one of ['A1', 'B1', 'C1', 'A2', 'B2', 'C2', 'A3', 'B3', 'C3'])
    Object.assign(cell(one), { value: '', formula: '', shown: undefined });
  assert.deepEqual(used(), [null, 'C5:E9']);
  // Of many cells Excel is asked for the last, by rows and by columns.
  app.used = 'A1:Z5000';
  app.found = { 'previous by rows': '$C$900', 'previous by columns': '$H$7' };
  assert.deepEqual(used()[0], 'A1:H900');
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
        { range: 'A1:C1', code: 'General' },
        { range: 'A2:A3', code: 'General' },
        { range: 'B2:B3', code: '#,##0' },
        { range: 'C2:C3', code: 'General' },
      ],
    },
  ]);
  assert.deepEqual(run({ do: 'cells', ...on('C2') })[0].values, [['#DIV/0!']]);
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

test('Mac Excel writes scattered cells together, and touches no others', () => {
  const { cell, log, run } = office();
  const rows = Array.from({ length: 120 }, (_, i) => i + 5);
  const fill = (row) => ['text ' + row, '00' + row, row, true, '', '#N/A'][(row / 2) % 6];
  const between = rows.filter((row) => row % 2 === 0);
  for (const row of between)
    for (const column of ['A', 'B']) {
      const own = cell(column + row);
      own.value = fill(row);
      if (own.value === '#N/A') Object.assign(own, { value: '', shown: '#N/A', stays: true });
    }
  // A formula, what one fills in, and a text that is bold in part stay as they are.
  Object.assign(cell('B40'), { formula: '=1', value: 1, stays: true });
  Object.assign(cell('B60'), { formula: '', value: 7, spilled: true, stays: true });
  Object.assign(cell('B80'), { value: 'partly', rich: true, stays: true });
  Object.assign(cell('B100'), { value: 5, number: '@', stays: true });
  const before = between.map((row) => [cell('A' + row), cell('B' + row)].map((one) => one.value));
  run({
    ...{ do: 'write', ...on('A5:B124') },
    cells: rows.map((row) =>
      row % 2 ? [row % 4 === 1 ? 'North' : 'South', 'no. ' + row] : [null, null],
    ),
  });
  for (const row of rows.filter((one) => one % 2)) {
    assert.equal(cell('A' + row).value, row % 4 === 1 ? 'North' : 'South');
    assert.equal(cell('B' + row).value, 'no. ' + row);
  }
  assert.deepEqual(
    between.map((row) => [cell('A' + row), cell('B' + row)].map((one) => one.value)),
    before,
  );
  // Those that get the same are named together, and the others go with what is between them.
  assert.deepEqual(log.slice(0, 2), ['write 30 at once', 'write 30 at once']);
  assert.ok(log.length < 20, log.join(', '));
});

test('an older Mac Excel gets its formulas in the older way', () => {
  const { app, cell, run } = office();
  app.old = true;
  run({ do: 'write', ...on('E1:E2'), cells: [['=UNIQUE(A2:A9)'], [5]] });
  assert.equal(cell('E1').formula, '=UNIQUE(A2:A9)');
  assert.deepEqual(run({ do: 'cells', ...on('E1:E2') })[0].formulas, [[0, 0, '=UNIQUE(A2:A9)']]);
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
    [block('A1:B1', true), block('A2:B2', false)],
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

test('Mac Excel tells the lines of each cell, whichever of two neighbors has them', () => {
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
  const thin = 'thin #BFBFBF';
  const own = (range, top, bottom, left, right) => ({
    range,
    look: { lines: { top, bottom, left, right } },
  });
  assert.deepEqual(run({ do: 'looks', ...on('E2:F4'), keys: ['lines'] })[0].blocks, [
    ...[own('E2', box, thin, box, 'none'), own('F2', box, thin, 'none', box)],
    ...[own('E3', thin, thin, box, 'none'), own('F3', thin, thin, 'none', box)],
    ...[own('E4', thin, box, box, 'none'), own('F4', thin, box, 'none', box)],
  ]);
  // The one above has it, and the one below shows it.
  cell('E7').lines[1] = 'continuous|border weight thin|0,0,0';
  assert.deepEqual(run({ do: 'looks', ...on('E8:F8'), keys: ['lines'] })[0].blocks, [
    own('E8', 'thin #000000', 'none', 'none', 'none'),
    own('F8', 'none', 'none', 'none', 'none'),
  ]);
  run({ do: 'likewise', ...on('H6:I8', { from: 'E2:F4' }) });
  assert.deepEqual(cell('H6').lines, [
    'continuous|border weight medium|0,0,0',
    'continuous|border weight thin|191,191,191',
    'continuous|border weight medium|0,0,0',
    'none',
  ]);
});

test('Mac Excel tells what holds for whole rows and columns, as Excel writes it', () => {
  const { app, run } = office();
  // What Excel 16.115 gave for A5:F11: D is filled, row 7 is bold, A9:C10 is one cell, A5 is in 10 points.
  app.xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="Default" ss:Name="Normal">
   <Alignment ss:Vertical="Bottom"/>
   <Borders/>
   <Font ss:FontName="Aptos Narrow" x:Family="Swiss" ss:Size="12"
    ss:Color="#000000"/>
   <Interior/>
   <NumberFormat/>
   <Protection/>
  </Style>
  <Style ss:ID="s26" ss:Name="Good &amp; new">
   <Font ss:FontName="Aptos Narrow" x:Family="Swiss" ss:Size="12"
    ss:Color="#006100"/>
   <Interior ss:Color="#C6EFCE" ss:Pattern="Solid"/>
  </Style>
  <Style ss:ID="s27" ss:Parent="s26">
   <Alignment ss:Horizontal="Center" ss:Vertical="Bottom" ss:WrapText="1"/>
  </Style>
  <Style ss:ID="s66">
   <Font ss:FontName="Aptos Narrow" x:Family="Swiss" ss:Color="#000000"/>
  </Style>
  <Style ss:ID="s69">
   <Interior ss:Color="#E9EEF8" ss:Pattern="Solid"/>
   <NumberFormat ss:Format="Fixed"/>
  </Style>
  <Style ss:ID="s70">
   <Font ss:FontName="Aptos Narrow" ss:Size="12" ss:Color="#000000" ss:Bold="1"/>
  </Style>
  <Style ss:ID="s71">
   <Font ss:FontName="Aptos Narrow" ss:Size="10.5" ss:Color="#000000" ss:Bold="1"/>
   <Interior ss:Color="#E9EEF8" ss:Pattern="Solid"/>
   <NumberFormat ss:Format="yyyy\\-mm\\-dd\\ \\¥\\$"/>
  </Style>
 </Styles>
 <Worksheet ss:Name="Shops">
  <Table ss:ExpandedColumnCount="6" ss:ExpandedRowCount="7"
   ss:DefaultColumnWidth="65" ss:DefaultRowHeight="16">
   <Column ss:Index="3" ss:Width="92"/>
   <Column ss:StyleID="s69" ss:AutoFitWidth="0"/>
   <Row>
    <Cell ss:StyleID="s66"/>
   </Row>
   <Row ss:Index="3" ss:StyleID="s70">
    <Cell ss:Index="4" ss:StyleID="s71"/>
   </Row>
   <Row ss:Index="5">
    <Cell ss:MergeAcross="2" ss:MergeDown="1"/>
    <Cell ss:Index="5" ss:StyleID="s27"><Data ss:Type="Error">#N/A</Data></Cell>
   </Row>
  </Table>
  <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">
   <PageBreaks><RowBreaks><RowBreak><Row>2</Row></RowBreak></RowBreaks></PageBreaks>
  </WorksheetOptions>
 </Worksheet>
</Workbook>`;
  /** One thing of each cell, row by row. Every cell is told once. */
  const told = (key) => {
    const rows = Array.from({ length: 7 }, () => Array(6).fill(''));
    for (const { range, look } of run({ do: 'looks', ...on('A5:F11'), keys: [key] })[0].blocks) {
      const [from, to = from] = range.split(':').map((end) => /^([A-Z]+)(\d+)$/.exec(end));
      for (let row = Number(from[2]); row <= Number(to[2]); row++)
        for (let column = columnOf(from[1]); column <= columnOf(to[1]); column++)
          rows[row - 5][column - 1] += String(look[key]);
    }
    return rows.map((row) => row.join(' '));
  };
  const plain = 'none none none #E9EEF8 none none';
  assert.deepEqual(told('fill'), [
    ...[plain, plain, plain, plain, 'none none none #E9EEF8 #C6EFCE none', plain, plain],
  ]);
  const not = Array(6).fill('false').join(' ');
  const bold = Array(6).fill('true').join(' ');
  assert.deepEqual(told('bold'), [not, not, bold, not, not, not, not]);
  const size = '12 12 12 12 12 12';
  assert.deepEqual(told('size'), [
    ...['10 12 12 12 12 12', size, '12 12 12 10.5 12 12', size, size, size, size],
  ]);
  assert.equal(told('number')[1], 'General General General 0.00 General General');
  assert.equal(told('number')[2], 'General General General yyyy-mm-dd ¥\\$ General General');
  assert.equal(told('align')[4], 'general general general general center general');
  assert.equal(told('wrap')[4], 'false false false false true false');
});

test('Mac Excel gives cells only the looks that they don’t have yet', () => {
  const { cell, log, run } = office();
  const look = {
    ...{ bold: true, italic: false, color: '#000000', fill: 'none', wrap: false },
    ...{ number: 'General', align: 'general', lines: { top: 'none', bottom: 'none' } },
  };
  run({ do: 'style', ...on('A1:C1'), look });
  assert.deepEqual([log, cell('B1').bold], [['paint $A$1:$C$1 bold'], true]);
  run({ do: 'style', ...on('A1:C2'), look });
  assert.deepEqual([log.slice(1), cell('B2').bold], [['paint $A$1:$C$2 bold'], true]);
  run({ do: 'style', ...on('A1:C2'), look });
  assert.equal(log.length, 2);
});

test('Mac Excel makes columns wide enough, and as they were', () => {
  const { log, run, shops } = office();
  assert.deepEqual(run({ do: 'width', ...on('A1:B9'), to: 'fit' }), [{ widths: [8.43, 8.43] }]);
  assert.deepEqual(shops.widths.slice(1, 3), [8.43, 60]);
  run({ do: 'width', ...on('B1'), to: [8.43] });
  assert.equal(shops.widths[2], 8.43);
  const width = (column) => `width $${column}$1:$${column}$${ROWS}`;
  assert.deepEqual(log, [width('A'), width('B'), width('B')]);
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
    `delete $B$1:$B$${ROWS} shift to left`,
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
  assert.deepEqual(run({ do: 'addSheet', name: 'Mai “26” "x"', after: 'Shops' }), [
    { name: 'Mai “26” "x"' },
  ]);
  const names = () => book.sheets.map(({ name }) => name);
  assert.deepEqual(names(), ['Shops', 'Mai “26” "x"', 'My notes', 'Budget']);
  run({ do: 'renameSheet', name: 'My notes', to: 'Notes' }, { do: 'removeSheet', name: 'Budget' });
  run({ do: 'removeSheet', name: 'Mai “26” "x"' });
  assert.deepEqual([names(), app.alerts], [['Shops', 'Notes'], true]);
  // One that can't have its name isn't left behind either.
  const { failed } = ask({
    ...{ op: 'workbookRun', guard: '/qa/Shop.xlsx' },
    steps: [{ do: 'addSheet', name: 'Notes' }],
  });
  assert.equal(failed, 'Excel 没有接受这项改动。');
  assert.deepEqual([names(), book.front, app.alerts], [['Shops', 'Notes'], 'Shops', true]);
});

test('Mac Excel lets no table grow over what is written next to it', () => {
  const { app, ask, run, shops } = office();
  const note = { do: 'write', ...on('A4'), cells: [['Note']] };
  const both = { automaticallyExpandTablesAsIType: true, automaticallyFillFormulas: true };
  run({ do: 'addTable', ...on('A1:C3') }, note);
  assert.deepEqual([shops.tables[0].at, app.habits], ['$A$1:$C$3', both]);
  // In another run it is there already, and a step that is refused leaves the habits as they were.
  const bad = { do: 'write', ...on('D2'), cells: [['=BAD(']] };
  assert.ok(ask({ op: 'workbookRun', guard: '/qa/Shop.xlsx', steps: [note, bad] }).failed);
  assert.deepEqual([shops.tables[0].at, app.habits], ['$A$1:$C$3', both]);
  // Somebody who has turned one of them off finds it off.
  app.habits.automaticallyFillFormulas = false;
  run(note);
  assert.deepEqual(app.habits, { ...both, automaticallyFillFormulas: false });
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
  assert.deepEqual(plain(own.given), { leftPosition: 192, top: 15, width: 480, height: 288 });
  assert.deepEqual(plain(own.series), [
    { 'series values': '=Shops!$B$2:$B$3', xvalues: '=Shops!$A$2:$A$3', name: '=Shops!$B$1' },
    { 'series values': "='My notes'!$B$2:$B$3", xvalues: '=Shops!$A$2:$A$3', name: 'Notes' },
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
  const { app, ask, cell } = office();
  const steps = Array.from({ length: 3 }, () => ({ do: 'cells', ...on('A1:B2') }));
  const request = { op: 'workbookRun', guard: '/qa/Shop.xlsx', steps };
  let time = 0;
  clock.now = () => (time += 25000);
  try {
    const { replies, failed } = ask(request);
    assert.deepEqual([replies.length, failed], [2, null]);
    // Of very many cells it gives back what there was no more time for.
    app.used = 'A1:C250000';
    const looks = { do: 'looks', ...on('A:C'), keys: ['bold'] };
    const [{ blocks, rest }] = ask({ ...request, steps: [looks] }).replies;
    assert.deepEqual(
      blocks.map(({ range }) => range),
      ['A1:C100000', 'A100001:C200000'],
    );
    assert.deepEqual(rest, ['A200001:C1048576']);
  } finally {
    clock.now = () => Date.now();
    app.used = undefined;
  }
  cell('A1').value = '字'.repeat(600000);
  assert.equal(ask(request).replies.length, 1);
  cell('A1').value = '字'.repeat(1400000);
  assert.deepEqual(ask(request).replies, [{ long: true }]);
});
