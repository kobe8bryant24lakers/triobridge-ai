import { dateFormatOf } from '../../workbook/calc';
import { dateIn, fromParts, isDateFormat, kept, numberIn } from '../../workbook/numbers';
import type { BlockInfo } from '../../workbook/profile';
import {
  columnNamed,
  grouped,
  plainWhere,
  readBy,
  readCondition,
  readShow,
  rowsBy,
  type By,
  type Show,
  type Unit,
} from '../../workbook/query';
import {
  addressOf,
  cellAt,
  columnName,
  columnsOf,
  mapped,
  overlaps,
  parseArea,
  referencesIn,
  sheetPrefix,
  shifted,
  type Area,
} from '../../workbook/refs';
import {
  isError,
  type Cell,
  type ChartSpec,
  type ChartType,
  type Entry,
  type Look,
  type Step,
} from '../../workbook/types';
import {
  areaIn,
  blockIn,
  fieldsOf,
  needless,
  noneLike,
  refuse,
  stepOn,
  writable,
  type Desk,
  type Fields,
  type Made,
} from './changes';
import { Draft } from './draft';
import { formulaFor, formulaIn, withCells } from './formula';
import { dateCode, formatOf, hasNumbers, isDay } from './ops-cells';
import { TOTAL } from './ops-total';
import { sheetNamed } from './read';
import { word } from './words';

/** How a table looks that is made here: quiet, and the same everywhere. */
const HEADER: Look = {
  ...{ bold: true, color: '#1F2A44', fill: '#E9EEF8', lines: { bottom: 'thin #2447A8' } },
};
const style = (area: Area, look: Look): Step => ({ do: 'style', ...stepOn(area), look });
const lineOf = (area: Area, row: number): Area => ({ ...area, top: row, bottom: row });
const bodyColumn = (area: Area, column: number, top: number, bottom = area.bottom): Area => ({
  ...{ sheet: area.sheet, top, bottom, left: column, right: column },
});
const TOTAL_ROW = /^\s*(?:grand\s+)?totals?\b|合\s*计|总\s*计|總\s*計/i;
const isFormula = (value: unknown): value is string =>
  typeof value === 'string' && /^\s*[=＝]/.test(value);

/** A name that a sheet can have. */
function sheetName(desk: Desk, given: unknown, but?: string): string {
  const name = String(given ?? '')
    .replace(/[:\\/?*[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^'+|'+$/g, '')
    .slice(0, 31)
    .trim();
  if (!name) return refuse('name is missing');
  const { sheets } = desk.read.info;
  if (sheets.some((one) => one.name !== but && one.name.toLowerCase() === name.toLowerCase()))
    return refuse(
      `there is a sheet “${name}” already. Choose another name, or change the cells of that one${
        desk.undo
          ? '. If your last changes made it, and it is wanted otherwise now, take them back with {"op":"undo"} before this'
          : ''
      }`,
    );
  return name;
}

/**
 * Formulas that were all written for the row below their own: a model takes the first row under the
 * header for row 3. They go up, when the last of them would look at a row that isn’t there.
 */
function aligned(rows: unknown[][], sheet: string, first: number) {
  const width = Math.max(0, ...rows.map((row) => row.length));
  const isData = (row: unknown[]) => !TOTAL_ROW.test(String(row[0] ?? ''));
  const last = first + rows.filter(isData).length - 1;
  for (let c = 0; c < width; c++) {
    const own = rows.flatMap((row, r) => {
      const value = row[c];
      if (!isFormula(value) || !isData(row)) return [];
      const refers = referencesIn(value, sheet).filter((area) => area.sheet === sheet);
      return [{ row, value, refers, at: first + r }];
    });
    const below = own.every(
      ({ value, refers, at }) =>
        refers.length > 0 &&
        !/\$\d/.test(value) &&
        refers.every(({ top, bottom }) => top === at + 1 && bottom === top),
    );
    if (own.length && below && own[own.length - 1].at === last)
      for (const { row, value } of own) row[c] = shifted(value, -1, 0);
  }
}
/** The sums of whole columns, as formulas: a model copies them from what it is shown. */
function sumsIn({ read }: Desk): Map<number, string> {
  const found = new Map<number, string>();
  const cells = new Set<number>();
  for (const [sheet, blocks] of read.blocks)
    for (const { body, columns } of blocks) {
      const grid = read.grids.get(sheet)!;
      for (const { column, kind, sum } of columns) {
        const own = { ...body, left: column, right: column };
        if (kind !== 'number' || sum === undefined || body.bottom === body.top) continue;
        for (let row = body.top; row <= body.bottom; row++) {
          const value = grid.value(row, column);
          if (typeof value === 'number') cells.add(value);
        }
        const exact = Number(sum.toPrecision(12));
        // Two columns with the same sum could both be meant.
        found.set(exact, found.has(exact) ? '' : `=SUM(${addressOf(own)})`);
      }
    }
  return new Map([...found].filter(([sum, text]) => text && sum > 100 && !cells.has(sum)));
}
/** The formats of a new sheet’s columns, in their order, by their names, or by range. */
function formatsOf(desk: Desk, given: unknown, headers: string[]): (string | undefined)[] {
  const found: (string | undefined)[] = [];
  // General says nothing: a date that a formula gives has to look like one all the same.
  const put = (column: number, code: unknown) => {
    const own = formatOf(desk, code);
    if (column >= 0 && own !== 'General') found[column] = own;
  };
  const columnOf = (name: string) =>
    headers.findIndex((one) => one.trim().toLowerCase() === name.trim().toLowerCase());
  const all = typeof given === 'object' && given !== null ? given : [given];
  if (!Array.isArray(all)) {
    for (const [name, code] of Object.entries(all)) put(columnOf(name), code);
    return found;
  }
  all.flat().forEach((one: unknown, c) => {
    if (typeof one !== 'object' || one === null) return put(c, one);
    const { range, column, name, number, format } = fieldsOf(one);
    const area = parseArea(String(range ?? ''), '');
    const code = number ?? format;
    if (area) {
      // The looks of the names are given already.
      if (area.bottom > 1 && code !== undefined)
        for (let own = area.left; own <= Math.min(area.right, 50); own++) put(own - 1, code);
    } else put(columnOf(String(column ?? name ?? '')), code);
  });
  return found;
}
export function sheet(desk: Desk, op: Fields): Made {
  const name = sheetName(desk, op.name);
  const headers = [op.headers ?? []].flat().map((one) => String(one ?? ''));
  const given = Array.isArray(op.rows) ? op.rows : [];
  const plain = given.length > 0 && given.every((row) => typeof row !== 'object' || row === null);
  const rows = (plain ? [given] : given).map((row): unknown[] =>
    Array.isArray(row) ? [...row] : headers.map((header) => fieldsOf(row)[header]),
  );
  const width = Math.max(headers.length, ...rows.map((row) => row.length));
  if (!width) return refuse('headers and rows are missing');
  if (width > 50 || rows.length > 1000) refuse('a new sheet can have 50 columns and 1,000 rows');
  const formats = formatsOf(desk, op.formats, headers);
  const first = headers.length ? 2 : 1;
  const last = first + rows.length - 1;
  const columnOf = (column: number) => rows.map((row) => row[column]);
  const isNumeric = (column: number) =>
    hasNumbers(columnOf(column), headers[column] ?? '', column === 0);
  // Its columns can stand by their names in formulas.
  const named = {
    columns: headers.map((head, c) => ({ name: head, column: c + 1 })),
    body: { sheet: name, top: first, bottom: last, left: 1, right: width },
  };
  rows.forEach((row, r) =>
    row.forEach((value, c) => {
      if (isFormula(value) && headers.length) row[c] = withCells(value, named, first + r);
    }),
  );
  // What a formula makes of a date is one, and dates don't add up.
  for (let pass = 0; pass < 2; pass++)
    for (let c = 0; c < width; c++) {
      const own = columnOf(c);
      if (formats[c]) continue;
      if (own.some(isDay)) formats[c] = 'yyyy-mm-dd';
      const formula = own.find(isFormula);
      const dated =
        formula &&
        dateFormatOf(formula, name, (area) => {
          if (area.sheet !== name) return dateCode(desk, `=${addressOf(area)}`, name);
          const code = formats[area.left - 1];
          return code && isDateFormat(code) ? code : undefined;
        });
      if (dated) formats[c] = dated;
    }
  if (op.total === true && !rows.some((row) => TOTAL_ROW.test(String(row[0] ?? '')))) {
    const amounts = (column: number) => {
      const code = formats[column] ?? 'General';
      // Shares and rates don't add up.
      const own = columnOf(column).filter(isFormula);
      const isRate = own.length > 0 && own.every((one) => one.includes('/'));
      return !isRate && !/%|@/.test(code) && !isDateFormat(code) && isNumeric(column);
    };
    rows.push(
      Array.from({ length: width }, (_, c) => {
        const letter = columnName(c + 1);
        if (c === 0) return word(['合计', 'Total'], headers);
        return amounts(c) ? `=SUM(${letter}${first}:${letter}${last})` : null;
      }),
    );
  }
  aligned(rows, name, first);
  const sums = sumsIn(desk);
  const area: Area = { ...cellAt(name, 1, 1), bottom: first + rows.length - 1, right: width };
  const entries: Entry[][] = rows.map((row, r) =>
    Array.from({ length: width }, (_, c): Entry => {
      const value = row[c] ?? null;
      const place = cellAt(name, first + r, c + 1);
      if (isFormula(value)) return formulaFor(desk, formulaIn(desk, value, name), place);
      if (typeof value === 'number') return sums.get(value) ?? value;
      if (typeof value !== 'string') return value as Entry;
      if (isDay(value)) return (dateIn(value.trim()) as { value: number }).value;
      // “1,200” among numbers is one.
      const number = formats[c] !== '@' && isNumeric(c) ? numberIn(value) : undefined;
      return number ? number.value : kept(value);
    }),
  );
  const isTotal = (row: unknown[]) => TOTAL_ROW.test(String(row[0] ?? ''));
  // A row with nothing but a name stands over the rows of its part.
  const isPart = (row: unknown[]) =>
    Boolean(row[0]) &&
    width > 2 &&
    row.slice(1).every((one) => one === null || one === undefined || one === '');
  const dropdowns = Object.entries(fieldsOf(op.options)).flatMap(([header, list]): Step[] => {
    const own = [list ?? []].flat().map(String);
    const named = headers.findIndex((one) => one.toLowerCase() === header.toLowerCase());
    // Under another name it is the column that has nothing else in it.
    const column =
      named >= 0
        ? named
        : headers.findIndex((_, c) => {
            const values = columnOf(c).filter(
              (one) => one !== null && one !== undefined && one !== '',
            );
            return values.length > 1 && values.every((one) => own.includes(String(one)));
          });
    const fits = own.length > 0 && own.every((one) => one && !one.includes(','));
    if (column < 0 || !fits || own.join(',').length > 255) return [];
    return [{ do: 'options', ...stepOn(bodyColumn(area, column + 1, first, last)), list: own }];
  });
  const cells = headers.length
    ? [Array.from({ length: width }, (_, c): Entry => kept(headers[c] ?? null)), ...entries]
    : entries;
  const { active } = desk.read.info;
  return {
    kind: 'sheet',
    ...{ name, area, entries: cells, at: area },
    steps: [
      {
        ...{ do: 'addSheet', name },
        after: sheetNamed(desk.read.info, String(op.after ?? active))?.name ?? active,
      },
      ...formats.flatMap((number, c) =>
        number && c < width ? [style(bodyColumn(area, c + 1, first), { number })] : [],
      ),
      { do: 'write', ...stepOn(area), cells },
      ...(headers.length ? [style(lineOf(area, 1), HEADER)] : []),
      ...rows.flatMap((row, r) =>
        isTotal(row)
          ? [style(lineOf(area, first + r), TOTAL)]
          : isPart(row)
            ? [style(lineOf(area, first + r), { bold: true })]
            : [],
      ),
      ...dropdowns,
      ...(headers.length ? [{ do: 'freeze' as const, sheet: name, rows: 1, columns: 0 }] : []),
      { do: 'width', ...stepOn(area), to: 'fit' },
    ],
  };
}

/** As many cells as are copied in one change. */
const MOST_COPIED = 100_000;
/** Rows of a table on a new sheet: those that meet a condition, in an order, or the first ones. */
export function copy(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.from ?? op.table ?? op.range);
  const { sheet } = block.body;
  const grid = desk.read.grids.get(sheet)!;
  const heads = block.columns.map(({ name, column }) => name || columnName(column));
  const columns = [op.columns ?? heads]
    .flat()
    .map(
      (one) =>
        columnNamed(block, one) ??
        refuse(`there is no column “${String(one)}”. The columns are ${heads.join(', ')}`),
    );
  const found = rowsBy(grid, block, { where: op.where, sort: op.sort ?? op.order });
  const first = Number(op.first ?? op.top ?? op.limit);
  const rows = first >= 1 ? found.slice(0, Math.floor(first)) : found;
  if (!rows.length) noneLike(desk, block, op.where);
  if (rows.length * columns.length > MOST_COPIED)
    refuse(`${rows.length} rows are too many for one copy. Take a filter with view instead`);
  const name = sheetName(desk, op.to ?? op.name ?? word(['筛选结果', 'Selection'], heads));
  // A formula goes along when all that it needs does. Of any other there is what it gives.
  const entryAt = (row: number, column: number, to: number): Entry => {
    const value = grid.value(row, column);
    const formula = grid.formula(row, column);
    if (!formula) return isError(value) ? value : (kept(value) as Entry);
    let whole = !formula.includes('!') && referencesIn(formula, sheet).length > 0;
    const own = mapped(formula, sheet, (one) => {
      const at = columns.indexOf(one.left);
      whole &&= one.top === row && one.bottom === row && one.left === one.right && at >= 0;
      return whole ? { ...one, top: to, bottom: to, left: at + 1, right: at + 1 } : one;
    });
    if (whole) return own;
    return grid.isUnknown(row, column) || isError(value)
      ? `=${addressOf(cellAt(sheet, row, column))}`
      : (kept(value) as Entry);
  };
  const entries: Entry[][] = [
    columns.map((one) => kept(heads[one - block.area.left]) as Entry),
    ...rows.map((row, r) => columns.map((column) => entryAt(row, column, r + 2))),
  ];
  const area: Area = { ...cellAt(name, 1, 1), bottom: entries.length, right: columns.length };
  return {
    kind: 'sheet',
    ...{ name, area, entries, at: area },
    steps: [
      { ...{ do: 'addSheet', name }, after: sheet },
      ...columns.flatMap((column, c) => {
        const number = codeOf(block, column);
        return number ? [style(bodyColumn(area, c + 1, 2), { number })] : [];
      }),
      { do: 'write', ...stepOn(area), cells: entries },
      style(lineOf(area, 1), HEADER),
      { do: 'freeze', sheet: name, rows: 1, columns: 0 },
      { do: 'width', ...stepOn(area), to: 'fit' },
    ],
  };
}

const PERIODS: Record<Unit, readonly [string, string]> = {
  year: ['年', 'Year'],
  quarter: ['季度', 'Quarter'],
  month: ['月份', 'Month'],
  day: ['日期', 'Day'],
};
/** What a column of a summary is called. */
function nameOf({ as, column }: Show, block: BlockInfo): string {
  const names = block.columns.map(({ name }) => name);
  const own = block.columns.find((one) => one.column === column)?.name ?? '';
  switch (as) {
    case 'sum':
      return own || word(['合计', 'Sum'], names);
    case 'average':
      return word([`平均${own}`, `Average ${own}`], names);
    case 'count':
      return word(own ? [`${own}数量`, `Number of ${own}`] : ['数量', 'Count'], names);
    case 'min':
      return word([`最低${own}`, `Lowest ${own}`], names);
    case 'max':
      return word([`最高${own}`, `Highest ${own}`], names);
    case 'distinct':
      return word([`不同${own}数`, `Different ${own}`], names);
  }
}

/** The groups of one column: what stands for each, and the conditions its rows meet. */
interface Label {
  entry: Entry;
  criteria: (cell: string) => string[];
}
/** What SUMIFS looks for, with its signs taken as they are. */
const quoted = (sign: string, value: string) =>
  `"${sign}${value.replace(/[~*?]/g, '~$&').replace(/"/g, '""')}"`;
function labelOf(key: Cell, { unit }: By, isDate: boolean, empty: string): Label {
  if (key === null) return { entry: empty, criteria: () => ['"="'] };
  if (typeof key !== 'string') return { entry: key, criteria: (cell) => [cell] };
  if (unit) {
    const [year, rest = '1', day = '1'] = key.split('-');
    // A year is a number, a month its first day, and a quarter has no format of its own.
    if (unit === 'year')
      return {
        entry: Number(year),
        criteria: (cell) => [`">="&DATE(${cell},1,1)`, `"<"&DATE(${cell}+1,1,1)`],
      };
    if (unit === 'month')
      return {
        entry: fromParts(Number(year), Number(rest), 1),
        criteria: (cell) => [`">="&${cell}`, `"<"&EDATE(${cell},1)`],
      };
    if (unit === 'day')
      return {
        entry: fromParts(Number(year), Number(rest), Number(day)),
        criteria: (cell) => [`">="&${cell}`, `"<"&${cell}+1`],
      };
    const month = Number(rest.slice(1)) * 3 - 2;
    return {
      entry: key,
      criteria: () => [`">="&DATE(${year},${month},1)`, `"<"&DATE(${year},${month + 3},1)`],
    };
  }
  const date = isDate ? dateIn(key) : undefined;
  if (date && 'value' in date) return { entry: date.value, criteria: (cell) => [cell] };
  // Signs at its beginning, or stars in it, would say something else.
  const plain = !/[~*?]|^[<>=]/.test(key) && key.length < 256;
  return { entry: kept(key), criteria: (cell) => [plain ? cell : quoted('=', key)] };
}
/** Conditions as SUMIFS takes them, or nothing when it can’t. */
function criteriaOf(where: unknown, block: BlockInfo): [number, string][] | undefined {
  const SIGNS: Record<string, string> = {
    ...{ is: '=', not: '<>', above: '>', below: '<', from: '>=', to: '<=' },
  };
  const found: [number, string][] = [];
  for (const { column: name, ...tests } of plainWhere(where)) {
    const column = columnNamed(block, name)!;
    for (const [test, value] of Object.entries(tests)) {
      const date = typeof value === 'string' ? dateIn(value) : undefined;
      const amount = date && 'value' in date ? date.value : value;
      if (test === 'contains')
        found.push([column, `"*${quoted('', String(value)).slice(1, -1)}*"`]);
      else if (test === 'blank') found.push([column, value ? '"="' : '"<>"']);
      else if (SIGNS[test] && (typeof amount === 'string' || typeof amount === 'number'))
        found.push([column, quoted(SIGNS[test], String(amount))]);
      else return undefined;
    }
  }
  return found;
}
const codeOf = (block: BlockInfo, column: number | undefined) => {
  const code = block.columns.find((one) => one.column === column)?.formats[0]?.[0];
  return code === 'General' ? undefined : code;
};

/** As many groups as a summary has room for. */
const MOST_GROUPS = 500;

export function summarize(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.from ?? op.range ?? op.table);
  const { body } = block;
  const heads = block.columns.map(({ name }) => name);
  const by = [op.by ?? refuse('by is missing')].flat().map((one) => readBy(one, block));
  if (by.length > 2) refuse('by can have one or two columns');
  const show = [op.show ?? 'count'].flat().map((one) => {
    const plain = typeof one === 'string' && columnNamed(block, one) !== undefined;
    return (
      readShow(plain ? `sum ${one}` : one, block) ??
      refuse(
        `show can be like "sum Revenue", "average Price" or "count", and not ${JSON.stringify(one)}. The columns are ${heads.join(', ')}`,
      )
    );
  });
  readCondition(op.where, block);
  const { rows } = grouped(desk.read.grids.get(body.sheet)!, block, {
    by: op.by,
    show: show.map(({ as, column }) => (column ? { as, column: columnName(column) } : as)),
    where: op.where,
  });
  if (!rows.length) noneLike(desk, block, op.where);
  if (rows.length > MOST_GROUPS)
    refuse(
      `that makes ${rows.length} groups. Group by something with fewer values, or dates by month or year`,
    );
  const named = [op.names ?? []].flat().map(String);
  const columns = [
    ...by.map(({ column, unit }) =>
      unit
        ? word(PERIODS[unit], heads)
        : block.columns.find((one) => one.column === column)!.name || columnName(column),
    ),
    ...show.map((one) => nameOf(one, block)),
  ].map((name, i) => named[i] || name);
  // Two columns of one name can't be told apart.
  columns.forEach((name, i) => {
    if (columns.indexOf(name) < i) columns[i] = `${name} ${i + 1}`;
  });

  const to = op.to ?? op.name;
  const target = typeof to === 'string' && parseArea(to, body.sheet) && areaIn(desk, to, 'to');
  const onNew = target
    ? undefined
    : sheetName(desk, to ?? word([`按${columns[0]}汇总`, `By ${columns[0]}`], heads));
  const { sheet, top, left } = target || cellAt(onNew!, 1, 1);
  const total = op.total === false || rows.length < 2 ? 0 : 1;
  const [first, last] = [top + 1, top + rows.length];
  const area = { sheet, top, left, bottom: last + total, right: left + columns.length - 1 };
  if (target) {
    writable(desk, area);
    if (!desk.read.grids.get(sheet)?.isFree(area))
      refuse(
        `${addressOf(area)} isn’t free, and the summary needs that much room. Put it on a new sheet, or somewhere else`,
      );
  }
  const prefix = sheet === body.sheet ? '' : sheetPrefix(body.sheet);
  const range = (column: number) =>
    `${prefix}$${columnName(column)}$${body.top}:$${columnName(column)}$${body.bottom}`;
  const empty = word(['（空白）', '(blank)'], heads);
  const conditions = criteriaOf(op.where, block);
  const FUNCTIONS = { sum: 'SUMIFS', average: 'AVERAGEIFS', min: 'MINIFS', max: 'MAXIFS' };
  const lines = rows.map((row, r): { labels: Label[]; cells: Entry[] } => {
    const labels = by.map((one, k) => labelOf(row[k], one, isDate(block, one.column), empty));
    const pairs = [
      ...labels.flatMap(({ criteria }, k) =>
        criteria(`$${columnName(left + k)}${first + r}`).map(
          (is) => `${range(by[k].column)},${is}`,
        ),
      ),
      ...(conditions ?? []).map(([column, is]) => `${range(column)},${is}`),
    ].join(',');
    const cells = show.map(({ as, column }, i): Entry => {
      if (as === 'distinct' || !conditions || row[by.length + i] === null)
        return row[by.length + i];
      if (as === 'count') return `=COUNTIFS(${pairs}${column ? `,${range(column)},"<>"` : ''})`;
      return `=${FUNCTIONS[as]}(${range(column!)},${pairs})`;
    });
    return { labels, cells };
  });
  const entries: Entry[][] = [
    columns.map((name) => kept(name)),
    ...lines.map(({ labels, cells }) => [...labels.map(({ entry }) => entry), ...cells]),
  ];
  if (total)
    entries.push([
      ...by.map((_, k) => (k ? null : word(['合计', 'Total'], heads))),
      ...show.map(({ as, column }, i): Entry => {
        const letter = columnName(left + by.length + i);
        const own = `${letter}${first}:${letter}${last}`;
        if (as === 'sum' || as === 'count') return `=SUM(${own})`;
        if (as === 'min' || as === 'max') return `=${as.toUpperCase()}(${own})`;
        return as === 'average' && !op.where ? `=AVERAGE(${range(column!)})` : null;
      }),
    ]);
  const codes = [
    ...by.map(({ column, unit }) =>
      unit === 'month'
        ? 'yyyy-mm'
        : unit === 'day'
          ? 'yyyy-mm-dd'
          : unit
            ? undefined
            : codeOf(block, column),
    ),
    ...show.map(({ as, column }) =>
      as === 'count' || as === 'distinct'
        ? '#,##0'
        : (codeOf(block, column) ?? usual(rows, by.length)),
    ),
  ];
  const steps = (cells: Entry[][]): Step[] => [
    ...(onNew ? [{ do: 'addSheet' as const, name: onNew, after: body.sheet }] : []),
    ...codes.flatMap((number, i) =>
      number ? [style(bodyColumn(area, left + i, first), { number })] : [],
    ),
    { do: 'write', ...stepOn(area), cells },
    style(lineOf(area, top), HEADER),
    ...(total ? [style(lineOf(area, area.bottom), TOTAL)] : []),
    ...(onNew ? [{ do: 'freeze' as const, sheet: onNew, rows: 1, columns: 0 }] : []),
    { do: 'width', ...stepOn(area), to: 'fit' },
  ];
  // Excel compares texts a little otherwise. Where a formula would say something else than the
  // rows do, what they say is written.
  const trial = new Draft(desk.read);
  trial.make(steps(entries));
  const grid = trial.read.grids.get(sheet)!;
  rows.forEach((row, r) =>
    show.forEach((_, i) => {
      const [at, column] = [first + r, left + by.length + i];
      const value = row[by.length + i];
      if (!grid.isUnknown(at, column) && !same(grid.value(at, column), value))
        entries[1 + r][by.length + i] = value;
    }),
  );
  return {
    kind: 'summary',
    ...{ from: block.area, by: columns.slice(0, by.length), show: columns.slice(by.length) },
    ...{ area, groups: rows.length, at: area },
    ...(onNew && { onNew }),
    steps: steps(entries),
  };
}
const isDate = (block: BlockInfo, column: number) =>
  block.columns.find((one) => one.column === column)?.kind === 'date';
const same = (one: Cell, other: Cell) =>
  one === other ||
  (typeof one === 'number' &&
    typeof other === 'number' &&
    Math.abs(one - other) <= Math.abs(other) * 1e-9 + 1e-9) ||
  (isError(one) && isError(other));
/** The format of amounts that have none of their own. */
const usual = (rows: Cell[][], from: number) =>
  rows.some((row) => row.slice(from).some((one) => typeof one === 'number' && one % 1 !== 0))
    ? '#,##0.00'
    : '#,##0';

const TYPES: Record<string, ChartType> = {
  ...{ column: 'column', columns: 'column', bar: 'bar', bars: 'bar', line: 'line', lines: 'line' },
  ...{ area: 'area', pie: 'pie', doughnut: 'doughnut', donut: 'doughnut', scatter: 'scatter' },
  ...{ xy: 'scatter', 'stacked column': 'stacked column', 'stacked bar': 'stacked bar' },
  stacked: 'stacked column',
};
/** More than this can't be told apart in a chart of columns or slices. */
const MOST_POINTS = 60;
const MOST_SERIES = 12;

const typeIn = (given: unknown): ChartType =>
  TYPES[String(given).toLowerCase()] ??
  refuse(`type can be ${[...new Set(Object.values(TYPES))].join(', ')}`);

/** The chart that a name or a title means, on the sheet that is named or on any. */
function findChart({ read }: Desk, op: Fields, given: unknown) {
  const { info } = read;
  const plain = (text: unknown) =>
    String(text ?? '')
      .trim()
      .toLowerCase();
  const on = op.sheet === undefined ? undefined : sheetNamed(info, String(op.sheet))?.name;
  const all = info.sheets
    .filter(({ name }) => !on || name === on)
    .flatMap((sheet) => sheet.charts.map((chart) => ({ ...chart, sheet: sheet.name })));
  const own = all.filter((one) => [one.name, one.title].map(plain).includes(plain(given)));
  return own.find(({ sheet }) => sheet === info.active) ?? own[0];
}
export function chartNamed(desk: Desk, op: Fields, given: unknown) {
  const there = desk.read.info.sheets
    .flatMap(({ charts }) => charts)
    .map(({ title, name }) => `“${title || name}”`)
    .join(', ');
  return (
    findChart(desk, op, given) ??
    refuse(
      `there is no chart “${String(given)}”. ${there ? `There are ${there}` : 'There is none'}`,
    )
  );
}

export function chart(desk: Desk, op: Fields): Made {
  const given = op.data ?? op.range ?? op.table ?? op.from;
  const known = op.name === undefined ? undefined : findChart(desk, op, op.name);
  const wanted = op.type === undefined ? undefined : typeIn(op.type);
  if (
    op.name !== undefined &&
    (given === undefined || (known && wanted && wanted !== known.type))
  ) {
    // One that is there gets another kind or title, though a model may describe all of it anew.
    const { sheet, name, title: before } = known ?? chartNamed(desk, op, op.name);
    const type = wanted;
    const title = typeof op.title === 'string' ? op.title.trim().slice(0, 120) : undefined;
    if (!type && title === undefined) refuse('it needs another type or title for that chart');
    const next = { sheet, name, ...(type && { type }), ...(title !== undefined && { title }) };
    return {
      ...{ kind: 'rechart', ...next, called: before || name },
      steps: [{ do: 'changeChart', ...next }],
    };
  }
  const type = wanted ?? 'column';
  const block = blockIn(desk, given);
  const { sheet } = block.area;
  // Of a part of a table only that part.
  const named = typeof given === 'string' && parseArea(given, sheet) && areaIn(desk, given, 'data');
  const part = named && overlaps(named, block.body) && columnsOf(named) > 1 ? named : block.area;
  const columns = block.columns.filter(({ column }) => column >= part.left && column <= part.right);
  const [top, bottom] = [
    Math.max(block.body.top, part.top),
    Math.min(block.body.bottom, part.bottom),
  ];
  const { header } = block;
  const names = columns.map(({ name, column }) => name || columnName(column)).join(', ');
  const find = (name: unknown, what: string) => {
    const column =
      columnNamed(block, name) ?? columnOfRange(name, sheet) ?? columnShown(block, name);
    return (
      block.columns.find((one) => one.column === column) ??
      refuse(`there is no column “${String(name)}” for the ${what}. There are ${names}`)
    );
  };
  const cells = (column: number, from = top, to = bottom) =>
    addressOf({ sheet, top: from, bottom: to, left: column, right: column });
  let series: ChartSpec['series'];
  let labels: string | undefined;
  let points: number;
  let heads: string[];
  if (/^rows?$/i.test(String(op.by ?? op.series ?? ''))) {
    // Each row is a line of its own, by the names in the first column.
    const [first, ...others] = columns;
    if (header === undefined || !others.length)
      return refuse('by rows needs a header row, which has the labels');
    const line = (row: number) =>
      addressOf({
        ...{ sheet, top: row, bottom: row },
        ...{ left: others[0].column, right: others[others.length - 1].column },
      });
    const plain = (one: unknown) =>
      String(one ?? '')
        .trim()
        .toLowerCase();
    const wanted = op.values === undefined ? undefined : [op.values].flat().map(plain);
    const grid = desk.read.grids.get(sheet)!;
    const rows = Array.from({ length: bottom - top + 1 }, (_, i) => top + i).filter((row) => {
      const name = plain(grid.value(row, first.column));
      return wanted ? wanted.includes(name) : name;
    });
    if (!rows.length || rows.length > MOST_SERIES)
      return refuse(
        `that makes ${rows.length} rows, and a chart by rows can have 1 to ${MOST_SERIES}: name them in values`,
      );
    labels = line(header);
    series = rows.map((row) => ({ nameAt: cells(first.column, row, row), values: line(row) }));
    heads = rows.map((row) => String(grid.value(row, first.column)));
    points = others.length;
  } else {
    // What has no values yet has a formula that isn't known here.
    const isNumber = ({ kind, formula }: (typeof columns)[number]) =>
      kind === 'number' || (kind === 'empty' && Boolean(formula));
    const label =
      op.labels === undefined || op.labels === null
        ? columns.find((one) => !isNumber(one) && one.kind !== 'empty')
        : find(op.labels, 'labels');
    const wanted =
      op.values === undefined
        ? columns.filter((one) => one !== label && isNumber(one)).slice(0, 4)
        : [op.values].flat().map((one) => find(one, 'values'));
    const texts = wanted.find(({ kind, name }) => kind === 'text' && name);
    if (texts) refuse(`the column “${texts.name}” has texts, and no numbers`);
    if (!wanted.length) return refuse(`no column of ${addressOf(part)} has numbers`);
    if (wanted.length > MOST_SERIES) refuse(`a chart can have ${MOST_SERIES} series`);
    labels = label && cells(label.column);
    series = wanted.map(({ column, name }) => ({
      ...(header === undefined
        ? { name: name || columnName(column) }
        : { nameAt: cells(column, header, header) }),
      values: cells(column),
    }));
    heads = wanted.map(({ name }) => name).filter(Boolean);
    points = bottom - top + 1;
  }
  if (points > MOST_POINTS && !['line', 'scatter', 'area'].includes(type))
    refuse(
      `${points} rows are too many for a ${type} chart. Put them together first with summarize, and make the chart of that`,
    );
  if (type === 'pie' || type === 'doughnut') series = series.slice(0, 1);
  // A name for one that isn't there yet is what it is to be called.
  const title = [op.title, op.name].find(
    (one): one is string => typeof one === 'string' && one.trim() !== '',
  );
  // Beside the table, below the charts that are there or that come with this one.
  const target = typeof op.at === 'string' ? areaIn(desk, op.at, 'at') : undefined;
  const on = target?.sheet ?? sheet;
  const others = desk.read.info.sheets.find(({ name }) => name === on)?.charts.length ?? 0;
  const used = desk.read.blocks.get(on) ?? [];
  const right = Math.max(0, ...used.map(({ area }) => area.right));
  const place = target
    ? cellAt(on, target.top, target.left)
    : cellAt(on, block.area.top + others * CHART_ROWS, right + 2);
  const flat = type === 'bar' || type === 'stacked bar';
  const spec: ChartSpec = {
    ...{ type, title: (title ?? (heads.join(', ') || sheet)).trim().slice(0, 120), series },
    ...(labels && { labels }),
    at: addressOf(place, false),
    ...{ width: 480, height: flat ? Math.max(288, Math.min(720, 80 + points * 18)) : 288 },
  };
  return {
    kind: 'chart',
    ...{ sheet: on, chart: spec, at: place },
    steps: [{ do: 'addChart', sheet: on, chart: spec }],
  };
}
/** So many rows a chart is high, with a little room below it. */
const CHART_ROWS = 17;
/** The column of a summary in the words it was asked for: “sum Revenue”, or “count”. */
function columnShown(block: BlockInfo, name: unknown): number | undefined {
  const own = readShow(name, block);
  return own?.as === 'count' && own.column === undefined
    ? block.columns.find(({ formula }) => /^=COUNT/i.test(formula?.text ?? ''))?.column
    : own?.column;
}
function columnOfRange(name: unknown, sheet: string): number | undefined {
  const area = typeof name === 'string' ? parseArea(name, sheet) : undefined;
  return area && area.left === area.right ? area.left : undefined;
}

export function rename(desk: Desk, op: Fields): Made {
  const { info } = desk.read;
  const given = String(op.sheet ?? op.from ?? info.active);
  const from = sheetNamed(info, given)?.name ?? refuse(`there is no sheet “${given}”`);
  const to = sheetName(desk, op.name ?? op.to, from);
  if (to === from) needless('it has that name already');
  return { kind: 'rename', from, to, steps: [{ do: 'renameSheet', name: from, to }] };
}
