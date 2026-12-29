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
const XL_ERRORS = [
  ...['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'],
  ...['#SPILL!', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!', '#FIELD!', '#CALC!'],
];
const XL_LOOKS = [
  ...['number', 'bold', 'italic', 'underline', 'color', 'fill', 'size', 'font', 'align', 'wrap'],
  'lines',
];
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
const xlHex = (rgb) => (Array.isArray(rgb) ? pptHex(rgb) : null);
const xlAddress = (a, range) => String(a.getAddress(range)).replace(/\$/g, '');
/** The rows of a range, whatever Excel makes of a single cell, row or column. */
function xlTable(value, area) {
  if (!Array.isArray(value)) return [[value]];
  if (Array.isArray(value[0])) return value;
  return xlRows(area) === 1 ? [value] : value.map((one) => [one]);
}

function workbook(a, q) {
  const key = optional(() => String(a.activeWorkbook.fullName()), '');
  if (!key) fail('请先在 Excel 中打开一个工作簿。');
  // The one in front may be another one a moment later.
  const book = a.workbooks.byName(String(a.activeWorkbook.name()));
  if (q.op === 'workbook')
    return { guard: key, open: a.workbooks.fullName().map(String), info: xlBook(a, book) };
  if (q.guard !== key) fail(XL_OTHER_BOOK);
  if (q.steps.some((step) => !XL_READS.includes(step.do)) && optional(() => book.readOnly(), false))
    fail('工作簿为只读。');
  const until = Date.now() + XL_SECONDS * 1000;
  const replies = [];
  let failed = null;
  let said = 0;
  for (const step of q.steps) {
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
  const names = book.worksheets.name().map(String);
  const front = String(book.activeSheet.name());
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
    sheets: names.map((name) => xlSheet(a, book.worksheets.byName(name), name === front)),
    active: names.includes(front) ? front : names[0],
    // With a chart selected there are no cells.
    selected: optional(() => xlAddress(a, a.activeWindow.rangeSelection).split(','), []),
    names: known,
    manual: String(a.calculation()) === 'calculation manual',
    since1904: Boolean(optional(() => book.date1904(), false)),
  };
}
function xlSheet(a, sheet, inFront) {
  const info = { name: String(sheet.name()), tables: [], charts: [] };
  const used = xlUsed(a, sheet);
  if (used) info.used = used;
  if (String(sheet.visible()) !== 'sheet visible') info.hidden = true;
  if (sheet.protectContents()) info.locked = true;
  for (let i = 0; i < sheet.listObjects.length; i++) {
    const table = sheet.listObjects[i];
    info.tables.push({
      name: String(table.name()),
      range: xlAddress(a, table.rangeObject),
      totals: Boolean(table.total()),
    });
  }
  for (let i = 0; i < sheet.chartObjects.length; i++) {
    const { chart, ...holder } = xlHolder(sheet.chartObjects[i]);
    info.charts.push({ ...holder, ...xlChart(chart) });
  }
  const pivots = [];
  for (let i = 0; i < optional(() => sheet.pivotTables.length, 0); i++)
    pivots.push(xlAddress(a, sheet.pivotTables[i].tableRange2));
  if (pivots.length) info.pivots = pivots;
  // Only the window knows what is frozen, and only of the sheet it shows.
  if (inFront) {
    const { rows, columns } = xlFrozen(a);
    if (rows || columns) info.frozen = { rows, columns };
  }
  if (sheet.autofilterMode())
    info.filter = {
      range: xlAddress(a, sheet.autofilterObject.rangeObject),
      hides: Boolean(sheet.filterMode()),
    };
  return info;
}
const xlHolder = (holder) => ({ name: String(holder.name()), chart: holder.chart });
function xlChart(chart) {
  const kind = String(optional(() => chart.chartType(), ''));
  const type = Object.keys(XL_CHARTS).find((one) => XL_CHARTS[one] === kind);
  return {
    title: chart.hasTitle() ? String(optional(() => chart.chartTitle.caption(), '')) : '',
    type: type || (kind === 'line markers' ? 'line' : null),
  };
}
// The cells with something in them. Excel counts those that only look like something as well,
// which can be a whole column.
function xlUsed(a, sheet) {
  const used = xlAddress(a, sheet.usedRange);
  const area = xlArea(used);
  const size = xlRows(area) * xlColumns(area);
  if (size === 1) return String(sheet.ranges.byName(used).formula() || '') ? used : null;
  if (size <= 50000) return used;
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
    xlQuietly(a, () => a.delete(book.worksheets.byName(step.name)));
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
      return xlCells(a, sheet, step.range, until);
    case 'looks':
      return xlLooks(a, sheet, step.range, step.keys, until);
    case 'write':
      xlWrite(sheet, step.range, step.cells);
      return {};
    case 'style':
      xlPaint(a, range, xlArea(step.range), step.look);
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
      const { length } = sheet.listObjects;
      sheet.listObjects.push(a.ListObject({ rangeObject: range }));
      const table = sheet.listObjects[length];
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
      a.delete(sheet.chartObjects.byName(step.name));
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
  const added = a.Worksheet({ name });
  const { length } = book.worksheets;
  if (after && String(book.worksheets[length - 1].name()) !== after)
    a.make({
      new: 'worksheet',
      at: book.worksheets.byName(after).after,
      withProperties: { name },
    });
  else book.worksheets.push(added);
  const own = book.worksheets.byName(name);
  if (!own.exists()) {
    // It is there under a name that Excel gave it.
    xlQuietly(a, () => a.delete(book.activeSheet));
    fail(XL_REFUSED);
  }
  a.activateObject(book.worksheets.byName(front));
  return { name: String(own.name()) };
}

function xlCells(a, sheet, address, until) {
  const area = xlArea(address);
  const range = sheet.ranges.byName(address);
  const written = xlTable(range.formula(), area);
  const formulas = [];
  const values = xlTable(range.value2(), area).map((row, r) =>
    row.map((value, c) => {
      const entry = written[r][c];
      const isFormula = typeof entry === 'string' && entry.startsWith('=') && entry !== value;
      if (isFormula) formulas.push([r, c, entry]);
      if (value === '') return null;
      if (value != null) return value;
      // Excel says nothing of an error.
      return isFormula ? xlError(sheet, area.top + r, area.left + c) : null;
    }),
  );
  const formats = [];
  const rest = xlSplit(area, until, (part) => {
    const code = sheet.ranges.byName(xlName(part)).numberFormat();
    if (code == null) return false;
    formats.push({ range: xlName(part), code: String(code) });
    return true;
  });
  return { values, formulas, formats, ...(rest.length && { rest }) };
}
function xlError(sheet, row, column) {
  const cell = sheet.ranges.byName(col(column) + row);
  const text = String(optional(() => cell.stringValue(), ''));
  // One in a narrow column shows nothing but #.
  return XL_ERRORS.includes(text) ? text : '#VALUE!';
}
// Cuts an area until `take` can say one thing of each part, columns first: they mostly look alike.
// What there was no more time for is given back.
function xlSplit(area, until, take) {
  const open = [area];
  while (open.length) {
    if (Date.now() > until) return open.map(xlName);
    const part = open.pop();
    if (take(part)) continue;
    const { top, left, bottom, right } = part;
    if (right > left) {
      const middle = left + Math.floor((right - left - 1) / 2);
      open.push({ ...part, left: middle + 1 }, { ...part, right: middle });
    } else if (bottom > top) {
      const middle = top + Math.floor((bottom - top - 1) / 2);
      open.push({ ...part, top: middle + 1 }, { ...part, bottom: middle });
    }
  }
  return [];
}

function xlLooks(a, sheet, address, keys, until) {
  const blocks = [];
  const rest = xlSplit(xlArea(address), until, (part) => {
    const look = xlLook(a, sheet.ranges.byName(xlName(part)), part, keys);
    if (look) blocks.push({ range: xlName(part), look });
    return Boolean(look);
  });
  return { blocks, ...(rest.length && { rest }) };
}
/** How all cells of a part look, or nothing when they differ. */
function xlLook(a, range, area, keys) {
  const font = range.fontObject;
  const own = {
    number: () => range.numberFormat(),
    bold: () => font.bold(),
    italic: () => font.italic(),
    underline: () => {
      const line = font.underline();
      return line == null ? null : String(line) !== 'underline style none';
    },
    color: () => xlHex(font.color()),
    size: () => font.fontSize(),
    font: () => font.name(),
    fill: () => xlFill(range.interiorObject, area),
    align: () => {
      const align = range.horizontalAlignment();
      if (align == null) return null;
      const [side] = /left|center$|right/.exec(String(align)) || ['general'];
      return side;
    },
    wrap: () => range.wrapText(),
    lines: () => xlLines(a, range, area),
  };
  const look = {};
  for (const key of keys) {
    const value = own[key]();
    if (value == null) return null;
    look[key] = value;
  }
  return look;
}
function xlFill(interior, area) {
  const pattern = interior.pattern();
  if (pattern == null) return null;
  if (String(pattern) === 'pattern none') return 'none';
  const color = xlHex(interior.color());
  // Several colors are told as black.
  const single = xlRows(area) * xlColumns(area) === 1;
  if (single || color !== '#000000') return color;
  return interior.colorIndex() === 1 ? color : null;
}
function xlLine(a, range, edge) {
  const border = a.getBorder(range, { whichBorder: XL_EDGES[edge] });
  const style = border.lineStyle();
  if (style == null) return null;
  if (String(style) === 'line style none') return 'none';
  const weight = border.weight();
  const color = xlHex(border.color());
  if (weight == null || color == null) return null;
  const [kind] = /medium|thick/.exec(String(weight)) || ['thin'];
  return (String(style) === 'double' ? 'double' : kind) + ' ' + color;
}
/** The lines around an area and between its cells, or of each cell when they are all the same. */
function xlLines(a, range, area) {
  const lines = {};
  for (const edge of Object.keys(XL_EDGES)) {
    if (edge === 'rows' && xlRows(area) < 2) continue;
    if (edge === 'columns' && xlColumns(area) < 2) continue;
    const line = xlLine(a, range, edge);
    if (line == null) return null;
    lines[edge] = line;
  }
  const { top, bottom, left, right } = lines;
  const same = Object.values(lines).every((line) => line === top);
  return same ? { top, bottom, left, right } : lines;
}

function xlWrite(sheet, address, cells) {
  const { top, left } = xlArea(address);
  const put = (rows, r, c) => {
    const area = { top: top + r, left: left + c };
    const [bottom, right] = [area.top + rows.length - 1, area.left + rows[0].length - 1];
    const single = rows.length === 1 && rows[0].length === 1;
    sheet.ranges.byName(xlName({ ...area, bottom, right })).formula = single ? rows[0][0] : rows;
  };
  if (cells.every((row) => row.every((entry) => entry !== null))) return put(cells, 0, 0);
  // Nothing leaves a cell as it is, so only what is given is written, column by column.
  for (let c = 0; c < cells[0].length; c++)
    for (let r = 0; r < cells.length; r++) {
      let end = r;
      while (end < cells.length && cells[end][c] !== null) end++;
      if (end > r)
        put(
          cells.slice(r, end).map((row) => [row[c]]),
          r,
          c,
        );
      r = end;
    }
}

function xlPaint(a, range, area, look) {
  const set = {
    number: (code) => (range.numberFormat = code),
    bold: (on) => (range.fontObject.bold = on),
    italic: (on) => (range.fontObject.italic = on),
    underline: (on) =>
      (range.fontObject.underline = on ? 'underline style single' : 'underline style none'),
    color: (hex) => (range.fontObject.color = xlRgb(hex)),
    size: (points) => (range.fontObject.fontSize = points),
    font: (name) => (range.fontObject.name = name),
    fill: (hex) =>
      hex === 'none'
        ? (range.interiorObject.pattern = 'pattern none')
        : (range.interiorObject.color = xlRgb(hex)),
    align: (side) => (range.horizontalAlignment = 'horizontal align ' + side),
    wrap: (on) => (range.wrapText = on),
    lines: (lines) => {
      for (const edge of Object.keys(lines)) {
        // There is nothing between the rows of a single one.
        if (edge === 'rows' && xlRows(area) < 2) continue;
        if (edge === 'columns' && xlColumns(area) < 2) continue;
        const [kind, color] = lines[edge].split(' ');
        const border = a.getBorder(range, { whichBorder: XL_EDGES[edge] });
        if (kind === 'none') border.lineStyle = 'line style none';
        else {
          border.lineStyle = kind === 'double' ? 'double' : 'continuous';
          if (kind !== 'double') border.weight = 'border weight ' + kind;
          border.color = xlRgb(color);
        }
      }
    },
  };
  for (const key of XL_LOOKS) if (look[key] != null) set[key](look[key]);
}
// Pasting the looks would take the clipboard from the person.
function xlLikewise(a, sheet, { range, from }) {
  const [to, source] = [xlArea(range), xlArea(from)];
  const [down, over] = [to.top - source.top, to.left - source.left];
  xlSplit(source, Infinity, (part) => {
    const look = xlLook(a, sheet.ranges.byName(xlName(part)), part, XL_LOOKS);
    if (!look) return false;
    const { rows = look.lines.bottom, columns = look.lines.right } = look.lines;
    const area = {
      top: part.top + down,
      bottom: part.bottom + down,
      left: part.left + over,
      right: part.right + over,
    };
    const lines = { ...look.lines, rows, columns };
    xlPaint(a, sheet.ranges.byName(xlName(area)), area, { ...look, lines });
    return true;
  });
}
function xlWidths(a, sheet, { range, to }) {
  const { left, right } = xlArea(range);
  const columns = [];
  for (let column = left; column <= right; column++)
    columns.push(sheet.ranges.byName(col(column) + ':' + col(column)));
  const before = columns.map((one) => Number(one.columnWidth()));
  if (to === 'fit') a.autofit(sheet.ranges.byName(range).columns);
  columns.forEach((one, i) => {
    one.columnWidth =
      to === 'fit' ? Math.max(before[i], Math.min(60, Number(one.columnWidth()))) : to[i];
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
  const { length } = sheet.chartObjects;
  sheet.chartObjects.push(
    a.ChartObject({ leftPosition: corner.leftPosition(), top: corner.top(), width, height }),
  );
  const holder = sheet.chartObjects[length];
  const { chart } = holder;
  try {
    chart.chartType = XL_CHARTS[type];
    // Excel begins with what is around the cursor.
    while (chart.seriesCollection.length) a.delete(chart.seriesCollection[0]);
    for (const { name, nameAt, values } of series)
      chart.seriesCollection.push(
        a.Series({
          seriesValues: xlReference(values),
          ...(labels && { xvalues: xlReference(labels) }),
          ...((nameAt || name) && { name: nameAt ? xlReference(nameAt) : name }),
        }),
      );
    chart.chartType = XL_CHARTS[type];
    xlTitle(chart, title);
    const legend = series.length > 1 || type === 'pie' || type === 'doughnut';
    chart.hasLegend = legend;
    if (legend) chart.legendObject.position = 'legend position bottom';
    return String(holder.name());
  } catch (error) {
    optional(() => a.delete(holder), null);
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
  const { length } = range.formatConditions;
  range.formatConditions.push(a.FormatCondition(properties));
  const added = range.formatConditions[length];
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
    a.delete(one);
    return;
  }
}
function xlDropdown(a, range, { range: address, list }) {
  const { validation } = range;
  // Cells without any say so by an error, and so do those that differ. Of a single cell Excel
  // would look through the whole sheet.
  const kind = optional(() => String(validation.validationType()), '');
  const some = () => xlAddress(a, a.specialCells(range, { type: 'cell type all validation' }));
  if (!kind && address.includes(':') && optional(some, '')) fail(XL_OTHER_VALIDATION);
  let before = null;
  if (kind) {
    const source = kind === 'validate list' ? String(validation.formula1()) : '=';
    if (source.startsWith('=')) fail(XL_OTHER_VALIDATION);
    before = source.split(',').map((one) => one.trim());
  }
  if (kind) a.delete(validation);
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
