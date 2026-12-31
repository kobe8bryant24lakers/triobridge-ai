// The whole workbook, through Excel's scripting. What is done is worked out by the page
// (src/agent/book): here each step is only carried out, and says what was there before. The build
// puts this behind office-mac.js, whose `fail` and `optional` it needs.

const XL_OTHER_BOOK = '当前是另一个工作簿，没有改动。请回到原来的工作簿再试。';
const XL_REFUSED = 'Excel 没有接受这项改动。';
const XL_OTHER_VALIDATION = '这些单元格已有其他的数据验证，没有改动。';
const XL_READS = ['cells', 'looks', 'select'];
// A helper has 95 seconds and may say six million characters. It stops in time, and is asked for
// the rest.
const XL_SECONDS = 40;
const XL_MOST_SAID = 1500000;
const XL_MOST_OF_ONE = 4000000;
// So many cells are described in one go, which takes Excel less than a second.
const XL_MOST_AT_ONCE = 300000;
// Each stretch of cells that is written takes a moment of its own. More than these of a column go
// together, and more than those are too many even so. A range can be named in 255 letters.
const XL_MOST_WRITES = 20;
const XL_MOST_GROUPS = 40;
const XL_MOST_LETTERS = 255;
const XL_CHARTS = {
  column: 'column clustered',
  bar: 'bar clustered',
  line: 'line chart',
  area: 'area chart',
  pie: 'pie chart',
  doughnut: 'doughnut',
  scatter: 'xyscatter',
  'stacked column': 'column stacked',
  'stacked bar': 'bar stacked',
};
const XL_LOOKS = [
  ...['number', 'bold', 'italic', 'underline', 'color', 'fill', 'size', 'font', 'align', 'wrap'],
  'lines',
];
/** How a cell looks where the XML says nothing of it. */
const XL_PLAIN = {
  ...{ number: 'General', bold: false, italic: false, underline: false, color: '#000000' },
  ...{ fill: 'none', size: 10, font: 'Arial', align: 'general', wrap: false, lines: {} },
};
/** What formats are called there. Excel is asked for the code of the others, such as a date's. */
const XL_CODES = {
  ...{ Fixed: '0.00', Standard: '#,##0.00', Percent: '0.00%', Scientific: '0.00E+00' },
  'General Number': 'General',
};
const XL_EDGES = {
  top: 'edge top',
  bottom: 'edge bottom',
  left: 'edge left',
  right: 'edge right',
  rows: 'inside horizontal',
  columns: 'inside vertical',
};
const XL_ROWS = 1048576;
const XL_COLUMNS = 16384;

/** The rows and columns of B2:D9, A:C or 3:4. */
function xlArea(range) {
  const number = (letters) =>
    [...letters].reduce((sum, one) => sum * 26 + one.charCodeAt(0) - 64, 0);
  const [from, to = from] = range
    .replace(/\$/g, '')
    .split(':')
    .map((end) => /^([A-Z]*)(\d*)$/.exec(end));
  return {
    top: Number(from[2] || 1),
    left: from[1] ? number(from[1]) : 1,
    bottom: Number(to[2] || XL_ROWS),
    right: to[1] ? number(to[1]) : XL_COLUMNS,
  };
}
function xlName({ top, left, bottom, right }) {
  if (top === 1 && bottom === XL_ROWS) return col(left) + ':' + col(right);
  if (left === 1 && right === XL_COLUMNS) return top + ':' + bottom;
  const from = col(left) + top;
  const to = col(right) + bottom;
  return from === to ? from : from + ':' + to;
}
const xlRows = ({ top, bottom }) => bottom - top + 1;
const xlColumns = ({ left, right }) => right - left + 1;
const xlRgb = (hex) => [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16));
const xlAddress = (a, range) => String(a.getAddress(range)).replace(/\$/g, '');
/** All that is said of the elements of something at once, which is nothing where there are none. */
const xlAll = (said) => (Array.isArray(said) ? said : []);
/** The rows of a range, whatever Excel makes of a single cell, row or column. */
function xlTable(value, area) {
  if (!Array.isArray(value)) return [[value]];
  if (Array.isArray(value[0])) return value;
  return xlRows(area) === 1 ? [value] : value.map((one) => [one]);
}

// In the older way, that of an Excel before 2021, no formula fills several cells: =UNIQUE(A2:A9)
// would become =@UNIQUE(A2:A9), and give one value.
let xlFormula = 'formula2';

function workbook(a, q) {
  const key = optional(() => String(a.activeWorkbook.fullName()), '');
  if (!key) fail('请先在 Excel 中打开一个工作簿。');
  // The one in front may be another one a moment later.
  const book = a.workbooks.byName(String(a.activeWorkbook.name()));
  const older = optional(() => book.worksheets[0].ranges.byName('A1').formula2() == null, true);
  xlFormula = older ? 'formula' : 'formula2';
  if (q.op === 'workbook')
    return { guard: key, open: a.workbooks.fullName().map(String), info: xlBook(a, book) };
  if (q.guard !== key) fail(XL_OTHER_BOOK);
  if (q.steps.some((step) => !XL_READS.includes(step.do)) && optional(() => book.readOnly(), false))
    fail('工作簿为只读。');
  const paused = xlHabits(a, book, q.steps);
  paused.forEach((habit) => (a.autocorrectObject[habit] = false));
  try {
    return xlRun(a, book, q.steps);
  } finally {
    paused.forEach((habit) => (a.autocorrectObject[habit] = true));
  }
}
// Excel lets a table grow over what is written next to it, and fills a formula down its column. The
// steps say all of it themselves, so these habits pause where there are tables.
function xlHabits(a, book, steps) {
  const written = steps.flatMap((step) => (step.do === 'write' ? [step.sheet] : []));
  const has = (sheet) => optional(() => book.worksheets.byName(sheet).listObjects.length, 0) > 0;
  const added = steps.some((step) => step.do === 'addTable');
  if (!written.length || !(added || [...new Set(written)].some(has))) return [];
  return ['automaticallyExpandTablesAsIType', 'automaticallyFillFormulas'].filter((habit) =>
    optional(() => a.autocorrectObject[habit](), false),
  );
}
function xlRun(a, book, steps) {
  const until = Date.now() + XL_SECONDS * 1000;
  const replies = [];
  let failed = null;
  let said = 0;
  for (const step of steps) {
    if (replies.length && (Date.now() > until || said > XL_MOST_SAID)) break;
    try {
      const reply = xlCarry(a, book, step, until);
      const text = XL_READS.includes(step.do) ? JSON.stringify(reply) : '';
      // Other letters than those of English take more room.
      const length = text.length + 2 * (text.match(/[^\x00-\x7f]/g) || []).length;
      if (length > XL_MOST_OF_ONE) {
        replies.push({ long: true });
        break;
      }
      said += length;
      replies.push(reply);
    } catch (error) {
      const message = String(error.message || '');
      failed = /[\u3400-\u9fff]/.test(message) ? message : XL_REFUSED;
      break;
    }
  }
  return { replies, failed };
}

function xlBook(a, book) {
  const { worksheets } = book;
  const names = worksheets.name().map(String);
  const front = String(book.activeSheet.name());
  // Of all sheets at once: each question takes a while.
  const [shown, locked, filters, hides] = [
    ...[worksheets.visible().map(String), worksheets.protectContents()],
    ...[worksheets.autofilterMode(), worksheets.filterMode()],
  ];
  const known = [];
  for (
    let i = 0;
    i <
    Math.min(
      100,
      optional(() => book.namedItems.length, 0),
    );
    i++
  ) {
    const one = book.namedItems[i];
    const name = optional(() => String(one.name()), '');
    if (name && optional(() => one.visible(), true))
      known.push({ name, refers: optional(() => String(one.references()), '') });
  }
  return {
    name: String(book.name()),
    sheets: names.map((name, i) =>
      xlSheet(a, worksheets.byName(name), {
        ...{ name, inFront: name === front, hidden: shown[i] !== 'sheet visible' },
        ...{ locked: locked[i], filter: filters[i], hides: Boolean(hides[i]) },
      }),
    ),
    active: names.includes(front) ? front : names[0],
    // With a chart selected there are no cells.
    selected: optional(() => xlAddress(a, a.activeWindow.rangeSelection).split(','), []),
    names: known,
    // The sign that $ stands for in the formats that Excel is given, and only whole font sizes.
    currency: xlSign(a),
    wholeSizes: true,
    manual: String(a.calculation()) === 'calculation manual',
    since1904: Boolean(optional(() => book.date1904(), false)),
  };
}
function xlSheet(a, sheet, { name, inFront, hidden, locked, filter, hides }) {
  const info = { name, tables: [], charts: [] };
  const used = xlUsed(a, sheet);
  if (used) info.used = used;
  if (hidden) info.hidden = true;
  if (locked) info.locked = true;
  xlAll(sheet.listObjects.name()).forEach((name, i) => {
    const table = sheet.listObjects[i];
    info.tables.push({
      name: String(name),
      range: xlAddress(a, table.rangeObject),
      totals: Boolean(table.total()),
    });
  });
  xlAll(sheet.chartObjects.name()).forEach((name, i) => {
    info.charts.push({ name: String(name), ...xlChart(sheet.chartObjects[i].chart) });
  });
  const pivots = [];
  for (let i = 0; i < optional(() => sheet.pivotTables.length, 0); i++)
    pivots.push(xlAddress(a, sheet.pivotTables[i].tableRange2));
  if (pivots.length) info.pivots = pivots;
  // Only the window knows what is frozen, and only of the sheet it shows.
  if (inFront) {
    const { rows, columns } = xlFrozen(a);
    if (rows || columns) info.frozen = { rows, columns };
  }
  if (filter) info.filter = { range: xlAddress(a, sheet.autofilterObject.rangeObject), hides };
  return info;
}
function xlChart(chart) {
  const kind = String(optional(() => chart.chartType(), ''));
  const type = Object.keys(XL_CHARTS).find((one) => XL_CHARTS[one] === kind);
  return {
    title: chart.hasTitle() ? String(optional(() => chart.chartTitle.caption(), '')) : '',
    type: type || (kind === 'line markers' ? 'line' : null),
  };
}
const xlSign = (a) => String(a.getInternational({ dataType: 'currency_code' }));
// The cells with something in them. Excel counts those that only look like something as well,
// which can be a whole column.
function xlUsed(a, sheet) {
  const used = xlAddress(a, sheet.usedRange);
  const area = xlArea(used);
  if (xlRows(area) * xlColumns(area) <= 5000) {
    const filled = xlTable(sheet.usedRange[xlFormula](), area).flatMap((row, r) =>
      row.flatMap((entry, c) => (entry == null || entry === '' ? [] : [[r, c]])),
    );
    const [rows, columns] = [0, 1].map((of) => filled.map((one) => one[of]));
    if (!filled.length) return null;
    return xlName({
      ...{ top: area.top + Math.min(...rows), bottom: area.top + Math.max(...rows) },
      ...{ left: area.left + Math.min(...columns), right: area.left + Math.max(...columns) },
    });
  }
  const last = (searchOrder) =>
    xlArea(
      xlAddress(
        a,
        a.find(sheet.usedRange, {
          what: '*',
          lookIn: 'formulas',
          lookAt: 'part',
          searchOrder,
          searchDirection: 'search previous',
        }),
      ),
    );
  return optional(
    () => xlName({ ...area, bottom: last('by rows').bottom, right: last('by columns').right }),
    used,
  );
}
function xlFrozen(a) {
  const shown = a.activeWindow;
  const held = optional(() => shown.freezePanes(), false);
  return {
    rows: held ? Number(shown.splitRow()) : 0,
    columns: held ? Number(shown.splitColumn()) : 0,
  };
}

function xlCarry(a, book, step, until) {
  if (step.do === 'addSheet') return xlAddSheet(a, book, step);
  if (step.do === 'removeSheet') {
    xlQuietly(a, () => xlDelete(book.worksheets.byName(step.name)));
    return {};
  }
  if (step.do === 'renameSheet') {
    book.worksheets.byName(step.name).name = step.to;
    return {};
  }
  const sheet = book.worksheets.byName(step.sheet);
  const range = step.range ? sheet.ranges.byName(step.range) : null;
  switch (step.do) {
    case 'cells':
      return xlCells(a, sheet, step.range);
    case 'looks':
      return xlLooks(a, sheet, step.range, step.keys, until);
    case 'write':
      xlWrite(a, sheet, step.range, step.cells);
      return {};
    case 'style':
      xlStyle(a, sheet, step.range, step.look);
      return {};
    case 'likewise':
      xlLikewise(a, sheet, step);
      return {};
    case 'width':
      return xlWidths(a, sheet, step);
    case 'insert':
      a.insertIntoRange(range, { shift: step.move === 'down' ? 'shift down' : 'shift to right' });
      return {};
    case 'delete':
      a.deleteRange(range, { shift: step.move === 'up' ? 'shift up' : 'shift to left' });
      return {};
    case 'sort': {
      const { top, left, bottom } = xlArea(step.range);
      // Rows that are the same by one column keep their order, so the last column comes first.
      for (const { column, down } of [...step.by].reverse())
        a.sort(range, {
          key1: sheet.ranges.byName(
            xlName({ top, bottom, left: left + column, right: left + column }),
          ),
          order1: down ? 'sort descending' : 'sort ascending',
          header: 'header no',
          matchCase: false,
          orientation: 'sort columns',
        });
      return {};
    }
    case 'addTable': {
      const table = xlMake(a, 'listObject', sheet, { rangeObject: range });
      try {
        if (step.name) table.name = step.name;
        table.tableStyle = step.style || 'TableStyleMedium2';
        return { name: String(table.name()) };
      } catch (error) {
        optional(() => xlUnlist(a, table), null);
        throw error;
      }
    }
    case 'removeTable':
      xlUnlist(a, sheet.listObjects.byName(step.name));
      return {};
    case 'resizeTable':
      a.resize(sheet.listObjects.byName(step.name), { range });
      return {};
    case 'totals':
      sheet.listObjects.byName(step.name).total = step.on;
      return {};
    case 'addChart':
      return { name: xlAddChart(a, book, sheet, step.chart) };
    case 'removeChart':
      xlDelete(sheet.chartObjects.byName(step.name));
      return {};
    case 'changeChart': {
      const { chart } = sheet.chartObjects.byName(step.name);
      const before = xlChart(chart);
      if (step.type) chart.chartType = XL_CHARTS[step.type];
      if (step.title != null) xlTitle(chart, step.title);
      return { chart: before };
    }
    case 'addRule':
      return { name: xlAddRule(a, sheet, step) };
    case 'removeRule':
      xlRemoveRule(a, range, step);
      return {};
    case 'options':
      return xlDropdown(a, range, step);
    case 'freeze':
      return xlFreeze(a, book, step);
    case 'filter':
      return xlFilter(a, sheet, range, step);
    case 'select':
      a.goto({ reference: range });
      return {};
  }
  return fail('未知 Excel 操作。');
}
function xlUnlist(a, table) {
  // Its looks would stay behind as those of the cells.
  table.tableStyle = '';
  a.convertToRange(table);
}
/** Makes something in what holds it. Excel knows it by its name in scripts only: 'listObject'. */
const xlMake = (a, kind, at, withProperties) => a.make({ new: kind, at, withProperties });
/**
 * Excel deletes nothing for a script like this one, puts no sheet anywhere but before the one in
 * front, and adds nothing to a chart. For AppleScript it does. `given` has what the line names.
 */
function xlScript(line, given) {
  const own = Application.currentApplication();
  own.includeStandardAdditions = true;
  const names = Object.keys(given).join(', ');
  return own.runScript(
    `on run {${names}}\ntell application "Microsoft Excel"\n${line}\nend tell\nend run`,
    { withParameters: Object.values(given) },
  );
}
const xlDelete = (what) => xlScript('delete what', { what });
/** Does something that Excel would ask about. */
function xlQuietly(a, act) {
  const alerts = a.displayAlerts();
  a.displayAlerts = false;
  try {
    act();
  } finally {
    a.displayAlerts = alerts;
  }
}

function xlAddSheet(a, book, { name, after }) {
  const front = String(book.activeSheet.name());
  if (after) xlScript('make new worksheet at after what', { what: book.worksheets.byName(after) });
  else xlScript('make new worksheet at end of what', { what: book });
  // Excel goes to the new sheet, and has given it a name.
  const own = book.worksheets.byName(String(book.activeSheet.name()));
  try {
    own.name = name;
  } catch (error) {
    xlQuietly(a, () => xlDelete(own));
    throw error;
  } finally {
    a.activateObject(book.sheets.byName(front));
  }
  return { name };
}

function xlCells(a, sheet, address) {
  const area = xlArea(address);
  const range = sheet.ranges.byName(address);
  const written = xlTable(range[xlFormula](), area);
  const said = xlDescribed(a, sheet, area);
  const formulas = [];
  const values = xlTable(range.value2(), area).map((row, r) =>
    row.map((value, c) => {
      const entry = written[r][c];
      if (typeof entry === 'string' && entry.startsWith('=') && entry !== value)
        formulas.push([r, c, entry]);
      if (value !== '' && value != null) return value;
      // Of an error Excel says that it is an empty text.
      return said.errors.get(r + ',' + c) || null;
    }),
  );
  const code = xlOnce((style) => xlCode(a, sheet, said, style));
  const formats = xlBlocks(area, said, (r, c) => code(said.styles[said.rows[r].cells[c]]));
  return { values, formulas, formats: formats.map(({ range, value }) => ({ range, code: value })) };
}
function xlOnce(work) {
  const known = new Map();
  return (key) => {
    if (!known.has(key)) known.set(key, work(key));
    return known.get(key);
  };
}

/**
 * How all cells of an area look, by what Excel writes of it as XML: exactly, and in one question.
 * Asked for one thing after the other it takes long, and of cells that differ it says that they
 * aren't bold, aren't italic and don't wrap, and tells the lines of the last one. Half font sizes it
 * only tells here. (Large numbers are wrong in the XML, so values are never taken from it.)
 */
function xlDescribed(a, sheet, area, { around = false } = {}) {
  // Two cells share the line between them, whichever of them has it.
  const whole = around
    ? {
        ...{ top: Math.max(1, area.top - 1), left: Math.max(1, area.left - 1) },
        ...{ bottom: Math.min(XL_ROWS, area.bottom + 1) },
        right: Math.min(XL_COLUMNS, area.right + 1),
      }
    : area;
  const text = String(a.getXMLValue(sheet.ranges.byName(xlName(whole))));
  const sheetAt = text.indexOf('<Worksheet');
  const styles = xlStyles(text.slice(0, sheetAt));
  const end = text.indexOf('</Table>', sheetAt);
  const table = text.slice(text.indexOf('<Table', sheetAt), end < 0 ? undefined : end);
  const own = (given, name) => {
    const at = given.indexOf(' ss:' + name + '="');
    return at < 0
      ? undefined
      : given.slice(at + name.length + 6, given.indexOf('"', at + name.length + 6));
  };
  const plain = own(table.slice(0, table.indexOf('>')), 'StyleID') || 'Default';
  const errors = new Map();
  /** Texts of which parts look otherwise. */
  const rich = new Set();
  const [columns, rows] = [[], []];
  // Where something else begins: what isn't mentioned goes together.
  const [across, down] = [area, area].map(() => new Set());
  for (const at of [area.left, area.right + 1]) across.add(at);
  for (const at of [area.top, area.bottom + 1]) down.add(at);
  let [column, row, cell] = [whole.left - 1, whole.top - 1, 0];
  const tags = /<(Column|Row|Cell)\b([^>]*)>(?:<Data ss:Type="Error">([^<]*)<|(<ss:Data))?/g;
  for (const [, tag, given, error, parts] of table.matchAll(tags)) {
    const index = own(given, 'Index');
    const more = Number(own(given, 'Span') || 0);
    const style = own(given, 'StyleID');
    if (tag === 'Cell') {
      cell = index ? whole.left - 1 + Number(index) : cell + 1;
      if (style) {
        rows[rows.length - 1].cells.push([cell, style]);
        across.add(cell).add(cell + 1);
      }
      const place = row - area.top + ',' + (cell - area.left);
      if (error) errors.set(place, xlRead(error));
      if (parts) rich.add(place);
      cell += Number(own(given, 'MergeAcross') || 0);
    } else if (tag === 'Row') {
      row = index ? whole.top - 1 + Number(index) : row + 1;
      rows.push({ top: row, bottom: row + more, style, cells: [] });
      down.add(row).add(row + more + 1);
      row += more;
      cell = whole.left - 1;
    } else {
      column = index ? whole.left - 1 + Number(index) : column + 1;
      if (style) {
        columns.push({ left: column, right: column + more, style });
        across.add(column).add(column + more + 1);
      }
      column += more;
    }
  }
  const lanes = xlParts(across, whole.left, whole.right).map(([left, right]) => ({
    ...{ left, right },
    style: (columns.find((one) => one.left <= left && one.right >= left) || { style: plain }).style,
  }));
  const laneAt = new Map(lanes.map(({ left }, c) => [left, c]));
  let next = 0;
  const lines = xlParts(down, whole.top, whole.bottom).map(([top, bottom]) => {
    while (next < rows.length && rows[next].bottom < top) next++;
    const mentioned = next < rows.length && rows[next].top <= top ? rows[next] : { cells: [] };
    const cells = lanes.map(({ style }) => mentioned.style || style);
    for (const [column, style] of mentioned.cells) cells[laneAt.get(column)] = style;
    return { top, bottom, cells };
  });
  return { styles, columns: lanes, rows: lines, errors, rich };
}
/** The parts between marks. Of a long one the first and the last are apart: they have neighbors. */
function xlParts(marks, first, last) {
  const all = [...marks].filter((at) => at > first && at <= last).sort((one, other) => one - other);
  return [first, ...all].flatMap((from, i) => {
    const to = i < all.length ? all[i] - 1 : last;
    if (to - from < 2)
      return from === to
        ? [[from, to]]
        : [
            [from, from],
            [to, to],
          ];
    return [
      [from, from],
      [from + 1, to - 1],
      [to, to],
    ];
  });
}
const xlRead = (text) =>
  text.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (_, hex, number, name) =>
    name
      ? { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[name] || ''
      : String.fromCodePoint(hex ? parseInt(hex, 16) : Number(number)),
  );
/** The styles that cells of the XML have. What one doesn't say it has from the style it is based on. */
function xlStyles(text) {
  const styles = {};
  const given = (tag) =>
    Object.fromEntries(
      [...tag.matchAll(/([\w]+)="([^"]*)"/g)].map(([, name, value]) => [name, xlRead(value)]),
    );
  const color = (value, otherwise) =>
    /^#[0-9a-f]{6}$/i.test(value || '') ? value.toUpperCase() : otherwise;
  const read = {
    Alignment: ({ Horizontal = '', WrapText }) => ({
      align: ['Left', 'Center', 'Right'].includes(Horizontal)
        ? Horizontal.toLowerCase()
        : 'general',
      wrap: WrapText === '1',
    }),
    Font: ({ FontName, Size, Color, Bold, Italic, Underline = 'None' }) => ({
      ...{ font: FontName || XL_PLAIN.font, size: Number(Size || XL_PLAIN.size) },
      ...{ color: color(Color, '#000000'), bold: Bold === '1', italic: Italic === '1' },
      underline: Underline !== 'None',
    }),
    Interior: ({ Color, Pattern = 'None' }) => ({
      fill: Pattern === 'None' ? 'none' : color(Color, '#FFFFFF'),
    }),
    NumberFormat: ({ Format }) => ({ number: Format || 'General' }),
  };
  const kinds = { 2: 'medium', 3: 'thick' };
  for (const [, tag, inside = ''] of text.matchAll(
    /<Style\b([^>]*?)(?:\/>|>([\s\S]*?)<\/Style>)/g,
  )) {
    const { ID, Parent = 'Default' } = given(tag);
    const style = { ...XL_PLAIN, ...styles[Parent] };
    for (const name of Object.keys(read)) {
      const [, own] = RegExp('<' + name + '\\b([^>]*)>').exec(inside) || [];
      if (own !== undefined) Object.assign(style, read[name](given(own)));
    }
    if (inside.includes('<Borders')) style.lines = {};
    for (const [, own] of inside.matchAll(/<Border\b([^>]*)>/g)) {
      const { Position, LineStyle = 'None', Weight, Color } = given(own);
      const kind = LineStyle === 'Double' ? 'double' : kinds[Weight] || 'thin';
      if (LineStyle !== 'None')
        style.lines[Position.toLowerCase()] = kind + ' ' + color(Color, '#000000');
    }
    styles[ID] = style;
  }
  return styles;
}
/** The code of a style's number format. */
function xlCode(a, sheet, { rows, columns, styles }, style) {
  const said = style.number;
  if (XL_CODES[said]) return XL_CODES[said];
  // One with a name of its own, such as Short Date: Excel tells what is behind it here.
  if (/^(?!General$)(?:[A-Z][a-z]+[ /]?){1,2}$/.test(said))
    for (const row of rows) {
      const c = row.cells.findIndex((id) => styles[id] === style);
      if (c < 0) continue;
      const code = String(sheet.ranges.byName(col(columns[c].left) + row.top).numberFormat());
      return said.includes('Currency') ? code.replace(/\$/g, '"' + xlSign(a) + '"') : code;
    }
  return said.replace(/\\(.)/g, (both, sign) => ('-+/(): ¥￥€£₩₹'.includes(sign) ? sign : both));
}
/** The parts of an area whose cells are told to be the same. */
function xlBlocks(area, { rows, columns }, tell) {
  const inside = ({ top, left = area.left }) =>
    top >= area.top && top <= area.bottom && left >= area.left && left <= area.right;
  const lanes = columns.flatMap((one, c) => (inside({ ...one, top: area.top }) ? [c] : []));
  const lines = rows.flatMap((one, r) => (inside(one) ? [r] : []));
  const told = lines.map((r) => lanes.map((c) => tell(r, c)));
  const blocks = [];
  told.forEach((line, r) =>
    line.forEach((value, c) => {
      if (value === undefined) return;
      let right = c;
      while (line[right + 1] === value) right++;
      let bottom = r;
      const same = (next) => {
        for (let at = c; at <= right; at++) if (next[at] !== value) return false;
        return true;
      };
      while (told[bottom + 1] && same(told[bottom + 1])) bottom++;
      for (let down = r; down <= bottom; down++) told[down].fill(undefined, c, right + 1);
      const range = xlName({
        ...{ top: rows[lines[r]].top, bottom: rows[lines[bottom]].bottom },
        ...{ left: columns[lanes[c]].left, right: columns[lanes[right]].right },
      });
      blocks.push({ range, value });
    }),
  );
  return blocks;
}

function xlLooks(a, sheet, address, keys, until) {
  const blocks = [];
  const parts = xlPieces(a, sheet, xlArea(address));
  while (parts.length && (!blocks.length || Date.now() < until)) {
    const part = parts.shift();
    const said = xlDescribed(a, sheet, part, { around: keys.includes('lines') });
    const { rows, styles } = said;
    const code = xlOnce((style) => xlCode(a, sheet, said, style));
    const idAt = (r, c) => (rows[r] ? rows[r].cells[c] : undefined);
    const lineAt = (id, edge) => (id === undefined ? undefined : styles[id].lines[edge]);
    const look = xlOnce((ids) => {
      const [id, ...near] = ids.split('|');
      const own = { ...styles[id], number: keys.includes('number') && code(styles[id]) };
      const [above, below, before, after] = near.map((one) => one || undefined);
      if (keys.includes('lines'))
        own.lines = {
          top: own.lines.top || lineAt(above, 'bottom') || 'none',
          bottom: own.lines.bottom || lineAt(below, 'top') || 'none',
          left: own.lines.left || lineAt(before, 'right') || 'none',
          right: own.lines.right || lineAt(after, 'left') || 'none',
        };
      return JSON.stringify(Object.fromEntries(keys.map((key) => [key, own[key]])));
    });
    const tell = (r, c) =>
      look(
        keys.includes('lines')
          ? [idAt(r, c), idAt(r - 1, c), idAt(r + 1, c), idAt(r, c - 1), idAt(r, c + 1)].join('|')
          : idAt(r, c),
      );
    for (const { range, value } of xlBlocks(part, said, tell))
      blocks.push({ range, look: JSON.parse(value) });
  }
  return { blocks, ...(parts.length && { rest: parts.map(xlName) }) };
}
/** A large area in pieces, and what lies beyond the contents as one. */
function xlPieces(a, sheet, area) {
  if (xlRows(area) * xlColumns(area) <= XL_MOST_AT_ONCE) return [area];
  const used = xlArea(xlAddress(a, sheet.usedRange));
  const columns = Math.max(1, Math.min(area.right, used.right) - area.left + 1);
  const rows = Math.max(1, Math.floor(XL_MOST_AT_ONCE / columns));
  const pieces = [];
  let { top } = area;
  for (; top + rows <= Math.min(area.bottom, used.bottom); top += rows)
    pieces.push({ ...area, top, bottom: top + rows - 1 });
  return [...pieces, { ...area, top }];
}

function xlWrite(a, sheet, address, cells) {
  const { top, left } = xlArea(address);
  const nameOf = (r, c, rows, columns = 1) =>
    xlName({
      ...{ top: top + r, bottom: top + r + rows - 1 },
      ...{ left: left + c, right: left + c + columns - 1 },
    });
  const put = (range, value) => (sheet.ranges.byName(range)[xlFormula] = value);
  const write = (rows, r, c) =>
    put(
      nameOf(r, c, rows.length, rows[0].length),
      rows.length === 1 && rows[0].length === 1 ? rows[0][0] : rows,
    );
  if (cells.every((row) => row.every((entry) => entry !== null))) return write(cells, 0, 0);
  // Nothing leaves a cell as it is, so only what is given is written, column by column.
  for (let c = 0; c < cells[0].length; c++) {
    const entries = cells.map((row) => row[c]);
    let runs = xlRuns(entries);
    if (runs.length > XL_MOST_WRITES) {
      const groups = xlGroups(entries, runs, (r, rows) => nameOf(r, c, rows));
      if (groups) {
        for (const [range, value] of groups) put(range, value);
        continue;
      }
      runs = xlBetween(a, sheet, xlArea(nameOf(0, c, cells.length)), entries);
    }
    for (const { from, to } of runs)
      write(
        entries.slice(from, to).map((entry) => [entry]),
        from,
        c,
      );
  }
}
/** The stretches of a column that have something for their cells. */
function xlRuns(entries) {
  const runs = [];
  entries.forEach((entry, r) => {
    if (entry == null) return;
    const last = runs[runs.length - 1];
    if (last && last.to === r) last.to++;
    else runs.push({ from: r, to: r + 1 });
  });
  return runs;
}
/** Ranges that get the same, named together, unless that takes too many of them. */
function xlGroups(entries, runs, nameOf) {
  const ranges = new Map();
  for (const { from, to } of runs) {
    const value = entries[from];
    // Formulas that are written the same mean something else in each row.
    const same = entries.slice(from, to).every((entry) => entry === value);
    if (!same || (typeof value === 'string' && value.startsWith('='))) return undefined;
    const own = ranges.get(value) || [];
    const name = nameOf(from, to - from);
    const last = own[own.length - 1];
    if (last !== undefined && last.length + name.length < XL_MOST_LETTERS)
      own[own.length - 1] = last + ',' + name;
    else own.push(name);
    ranges.set(value, own);
    if (ranges.size > XL_MOST_GROUPS) return undefined;
  }
  const groups = [...ranges].flatMap(([value, own]) => own.map((range) => [range, value]));
  return groups.length <= XL_MOST_GROUPS ? groups : undefined;
}
/**
 * Fills in what the cells between those that are given have, so that they go over together, and
 * returns the stretches that this makes. Nobody may write into some of them: formulas, what a
 * formula fills in, errors and pictures, and texts of which parts look otherwise.
 */
function xlBetween(a, sheet, area, entries) {
  const range = sheet.ranges.byName(xlName(area));
  const said = xlDescribed(a, sheet, area);
  const written = xlTable(range[xlFormula](), area);
  const values = xlTable(range.value2(), area);
  const texts = new Set();
  for (const { top, bottom, cells } of said.rows)
    for (let row = top; row <= bottom && said.styles[cells[0]].number === '@'; row++)
      texts.add(row - area.top);
  const whole = entries.map((entry, r) => {
    if (entry !== null) return entry;
    const [formula, value] = [String(written[r][0]), values[r][0]];
    const isEmpty = value === '' || value == null;
    if (formula.startsWith('=') || (formula === '') !== isEmpty) return undefined;
    if (said.errors.has(r + ',0') || said.rich.has(r + ',0')) return undefined;
    if (isEmpty) return '';
    // In a cell for texts a number would become one.
    if (texts.has(r)) return typeof value === 'string' ? value : undefined;
    return typeof value === 'string' && xlLooksTyped(value) ? "'" + value : value;
  });
  return xlRuns(whole).flatMap(({ from, to }) => {
    // From the first one that is given to the last one.
    while (from < to && entries[from] === null) from++;
    while (to > from && entries[to - 1] === null) to--;
    for (let r = from; r < to; r++) entries[r] = whole[r];
    return from < to ? [{ from, to }] : [];
  });
}
/** Whether Excel may make something else of a text: 00123, 1-2, Mar 5 or true. */
const xlLooksTyped = (text) =>
  /^['=+\-@#]/.test(text) ||
  /^\s*(?:true|false)\s*$/i.test(text) ||
  /^[\s\d.,:/()+\-%$¥￥€£₩₹年月日时分秒上下午]*\d[\s\d.,:/()+\-%$¥￥€£₩₹年月日时分秒上下午元]*(?:e[+-]?\d+|[ap]m?)?\s*$/i.test(
    text,
  ) ||
  /^[\s\d./,-]*(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s\d./,-]*$/i.test(text);

/** Gives cells a look. What they have already takes no time. */
function xlStyle(a, sheet, address, look) {
  const keys = XL_LOOKS.filter((key) => look[key] != null);
  const area = xlArea(address);
  const range = sheet.ranges.byName(address);
  if (keys.length < 4) return xlPaint(a, range, area, look);
  const { blocks, rest } = xlLooks(a, sheet, address, keys, Infinity);
  const is = (key, now) =>
    key === 'lines'
      ? Object.values({ ...look.lines, ...now }).every((line) => line === 'none')
      : now === look[key];
  const missing = keys.filter((key) => rest || !blocks.every(({ look: now }) => is(key, now[key])));
  xlPaint(a, range, area, Object.fromEntries(missing.map((key) => [key, look[key]])));
}
// Each question to Excel takes a while, so what can be set together is.
function xlPaint(a, range, area, look) {
  const given = (own) =>
    Object.fromEntries(Object.entries(own).filter(([, value]) => value !== undefined));
  const { number, bold, italic, underline, color, fill, size, font, align, wrap, lines } = look;
  const letters = given({
    ...{ bold, italic, fontSize: size, name: font, color: color && xlRgb(color) },
    underline:
      underline === undefined
        ? undefined
        : underline
          ? 'underline style single'
          : 'underline style none',
  });
  if (Object.keys(letters).length) range.fontObject.properties = letters;
  const cells = given({
    ...{ wrapText: wrap, horizontalAlignment: align && 'horizontal align ' + align },
  });
  if (Object.keys(cells).length) range.properties = cells;
  // On its own, because Excel says nothing of one that it can't use when there is more with it.
  if (number !== undefined) range.numberFormat = number;
  if (fill === 'none') range.interiorObject.pattern = 'pattern none';
  else if (fill) range.interiorObject.color = xlRgb(fill);
  for (const edge of Object.keys(lines || {})) {
    // There is nothing between the rows of a single one.
    if (edge === 'rows' && xlRows(area) < 2) continue;
    if (edge === 'columns' && xlColumns(area) < 2) continue;
    const [kind, color] = lines[edge].split(' ');
    a.getBorder(range, { whichBorder: XL_EDGES[edge] }).properties =
      kind === 'none'
        ? { lineStyle: 'line style none' }
        : {
            lineStyle: kind === 'double' ? 'double' : 'continuous',
            ...(kind !== 'double' && { weight: 'border weight ' + kind }),
            color: xlRgb(color),
          };
  }
}
// Pasting the looks would take the clipboard from the person.
function xlLikewise(a, sheet, { range, from }) {
  const [to, source] = [xlArea(range), xlArea(from)];
  const [down, over] = [to.top - source.top, to.left - source.left];
  for (const { range: part, look } of xlLooks(a, sheet, from, XL_LOOKS, Infinity).blocks) {
    const { top, bottom, left, right } = xlArea(part);
    const at = { top: top + down, bottom: bottom + down, left: left + over, right: right + over };
    const between = (one, other) => (one === 'none' ? other : one);
    const { lines } = look;
    const rows = between(lines.bottom, lines.top);
    const columns = between(lines.right, lines.left);
    xlStyle(a, sheet, xlName(at), { ...look, lines: { ...lines, rows, columns } });
  }
}
function xlWidths(a, sheet, { range, to }) {
  const { left } = xlArea(range);
  const { columns } = sheet.ranges.byName(range);
  const before = columns.columnWidth().map(Number);
  if (to === 'fit') a.autofit(columns);
  const now = to === 'fit' ? columns.columnWidth().map(Number) : before;
  before.forEach((width, i) => {
    const next = to === 'fit' ? Math.max(width, Math.min(60, now[i])) : to[i];
    const own = col(left + i);
    if (next !== now[i]) sheet.ranges.byName(own + ':' + own).columnWidth = next;
  });
  return { widths: before };
}

/** A range with its sheet as formulas have it: Shops!B2:B9 is =Shops!$B$2:$B$9. */
function xlReference(place) {
  const at = place.lastIndexOf('!');
  return '=' + place.slice(0, at + 1) + place.slice(at + 1).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
}
function xlTitle(chart, title) {
  chart.hasTitle = title.length > 0;
  if (title) chart.chartTitle.caption = title;
}
function xlAddChart(a, book, sheet, { type, title, labels, series, at, width, height }) {
  const corner = sheet.ranges.byName(at);
  const [leftPosition, top] = [corner.leftPosition(), corner.top()];
  const holder = xlMake(a, 'chartObject', sheet, { leftPosition, top, width, height });
  const { chart } = holder;
  try {
    chart.chartType = XL_CHARTS[type];
    // Excel begins with what is around the cursor.
    while (chart.seriesCollection.length) xlDelete(chart.seriesCollection[0]);
    for (const { name, nameAt, values } of series) {
      const own = [
        ['series values', xlReference(values)],
        ...(labels ? [['xvalues', xlReference(labels)]] : []),
        ...(nameAt || name ? [['name', nameAt ? xlReference(nameAt) : name]] : []),
      ];
      const said = own.map(([key], i) => key + ':text' + i).join(', ');
      xlScript(`tell what to make new series at end with properties {${said}}`, {
        what: chart,
        ...Object.fromEntries(own.map(([, value], i) => ['text' + i, value])),
      });
    }
    chart.chartType = XL_CHARTS[type];
    xlTitle(chart, title);
    const legend = series.length > 1 || type === 'pie' || type === 'doughnut';
    chart.hasLegend = legend;
    if (legend) chart.legendObject.position = 'legend position bottom';
    return String(holder.name());
  } catch (error) {
    optional(() => xlDelete(holder), null);
    throw error;
  }
}

/** A formula for the first cell of a range, as one with the same meaning from the cursor's. */
function xlFromCursor(a, formula, first) {
  const converted = (formulaToConvert, from, to, relativeTo) =>
    String(
      a.convertFormula({
        formulaToConvert,
        fromReferenceStyle: from,
        toReferenceStyle: to,
        relativeTo,
      }),
    );
  return converted(converted(formula, 'A1', 'R1C1', first), 'R1C1', 'A1', a.activeCell);
}
function xlAddRule(a, sheet, { range: address, rule }) {
  const { when, color, fill, bold } = rule;
  const area = xlArea(address);
  const range = sheet.ranges.byName(address);
  const first = sheet.ranges.byName(col(area.left) + area.top);
  const cell = col(area.left) + area.top;
  const all = xlReference('!' + address).slice(2);
  const quoted = (text) => '"' + text.replace(/"/g, '""') + '"';
  const operators = {
    below: 'operator less',
    above: 'operator greater',
    equal: 'operator equal',
    'at least': 'operator greater equal',
    'at most': 'operator less equal',
  };
  // Excel's own kinds for these are out of reach here. The formulas say the same.
  const formulas = {
    containing: () => `=ISNUMBER(SEARCH(${quoted(when.text)},${cell}))`,
    duplicate: () => `=AND(${cell}<>"",COUNTIF(${all},${cell})>1)`,
    empty: () => `=LEN(TRIM(${cell}))=0`,
    error: () => `=ISERROR(${cell})`,
    largest: () =>
      `=AND(ISNUMBER(${cell}),${cell}>=LARGE(${all},MIN(${when.count},COUNT(${all}))))`,
    smallest: () =>
      `=AND(ISNUMBER(${cell}),${cell}<=SMALL(${all},MIN(${when.count},COUNT(${all}))))`,
    formula: () => when.formula,
  };
  const properties = operators[when.is]
    ? {
        formatConditionType: 'cell value',
        conditionOperator: operators[when.is],
        formula1:
          typeof when.value === 'string' ? '=' + quoted(when.value) : '=' + String(when.value),
      }
    : when.is === 'between'
      ? {
          formatConditionType: 'cell value',
          conditionOperator: 'operator between',
          formula1: '=' + when.from,
          formula2: '=' + when.to,
        }
      : {
          formatConditionType: 'expression',
          formula1: xlFromCursor(a, formulas[when.is](), first),
        };
  const added = xlMake(a, 'formatCondition', range, properties);
  if (color) added.fontObject.color = xlRgb(color);
  if (bold != null) added.fontObject.bold = bold;
  if (fill) added.interiorObject.color = xlRgb(fill);
  return 'type ' + String(added.formatConditionType());
}
/** The latest rule of this kind goes. */
function xlRemoveRule(a, range, { id }) {
  for (let i = range.formatConditions.length - 1; i >= 0; i--) {
    const one = range.formatConditions[i];
    if ('type ' + String(one.formatConditionType()) !== id) continue;
    xlDelete(one);
    return;
  }
}
function xlDropdown(a, range, { range: address, list }) {
  const { validation } = range;
  // Excel says nothing of cells without any, and of those that differ. Of a single cell it would
  // look through the whole sheet.
  const said = optional(() => validation.validationType(), null);
  const kind = said == null ? '' : String(said);
  const some = () => xlAddress(a, a.specialCells(range, { type: 'cell type all validation' }));
  if (!kind && address.includes(':') && optional(some, '')) fail(XL_OTHER_VALIDATION);
  let before = null;
  if (kind) {
    const source = kind === 'validate list' ? String(validation.formula1()) : '=';
    if (source.startsWith('=')) fail(XL_OTHER_VALIDATION);
    before = source.split(',').map((one) => one.trim());
  }
  if (kind) xlDelete(validation);
  if (list)
    a.addDataValidation(validation, {
      type: 'validate list',
      alertStyle: 'valid alert stop',
      formula1: list.join(','),
    });
  return { list: before };
}
function xlFreeze(a, book, { sheet, rows, columns }) {
  const front = String(book.activeSheet.name());
  if (front !== sheet) a.activateObject(book.worksheets.byName(sheet));
  try {
    const before = xlFrozen(a);
    const shown = a.activeWindow;
    shown.freezePanes = false;
    shown.scrollRow = 1;
    shown.scrollColumn = 1;
    shown.splitRow = rows;
    shown.splitColumn = columns;
    if (rows || columns) shown.freezePanes = true;
    return { frozen: before };
  } finally {
    if (front !== sheet) a.activateObject(book.sheets.byName(front));
  }
}
function xlFilter(a, sheet, range, { range: address, by }) {
  // A native table has a filter of its own.
  let table;
  if (range) {
    const { top, left } = xlArea(address);
    for (let i = 0; i < sheet.listObjects.length; i++) {
      const own = xlArea(xlAddress(a, sheet.listObjects[i].rangeObject));
      if (own.top <= top && own.bottom >= top && own.left <= left && own.right >= left)
        table = sheet.listObjects[i];
    }
  }
  const on = table ? table.showAutofilter() : sheet.autofilterMode();
  const before = on
    ? xlAddress(a, table ? table.rangeObject : sheet.autofilterObject.rangeObject)
    : null;
  if (on && sheet.filterMode()) a.showAllData(sheet);
  if (on && !table) sheet.autofilterMode = false;
  if (!range) return { range: before };
  if (table) table.showAutofilter = true;
  else a.autofilterRange(range);
  for (const { column, values, meets } of by || []) {
    const field = column + 1;
    if (values)
      a.autofilterRange(range, {
        field,
        criteria1: values.map((value) => value || '='),
        operator: 'filter by value',
      });
    else if (meets.length > 1)
      a.autofilterRange(range, {
        field,
        criteria1: meets[0],
        operator: 'autofilter and',
        criteria2: meets[1],
      });
    else a.autofilterRange(range, { field, criteria1: meets[0] });
  }
  return { range: before };
}
