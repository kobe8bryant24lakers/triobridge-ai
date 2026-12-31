import { dateIn, fromParts, kept } from '../../workbook/numbers';
import type { BlockInfo } from '../../workbook/profile';
import {
  columnNamed,
  grouped,
  orderOf,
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
  mapped,
  parseArea,
  referencesIn,
  rowsOf,
  sheetPrefix,
  type Area,
} from '../../workbook/refs';
import { isError, type Cell, type Entry, type Step } from '../../workbook/types';
import {
  areaIn,
  blockIn,
  fieldsOf,
  noneLike,
  refuse,
  stepOn,
  writable,
  type Desk,
  type Fields,
  type Found,
  type Made,
} from './changes';
import { Draft } from './draft';
import { shownValue } from './map';
import { column, gridOf, set } from './ops-cells';
import { bodyColumn, HEADER, lineOf, sheetName, style } from './ops-made';
import { TOTAL } from './ops-total';
import { word } from './words';

// What is made of one table or of several that belong together: rows of them on a sheet of their
// own, a summary, and values that one table has for the rows of another.

/** As many cells as are copied in one change. */
const MOST_COPIED = 100_000;
/** As many tables as go into one. */
const MOST_SOURCES = 24;
/** The tables that an operation is about. Each may have a condition of its own. */
const sourcesIn = (op: Fields): { from: unknown; where: unknown }[] => {
  const given = op.from ?? op.range ?? op.table;
  const all = (Array.isArray(given) ? given : [given]).map((one: unknown) => {
    const own = fieldsOf(one);
    return own.from === undefined
      ? { from: one, where: op.where }
      : { from: own.from, where: own.where ?? op.where };
  });
  return all.length <= MOST_SOURCES
    ? all
    : refuse(`from can have ${MOST_SOURCES} tables, and not ${all.length}`);
};
/** What tells a table from the others: its sheet, or its place where it isn’t alone there. */
const sourceName = ({ read }: Desk, { area, table }: BlockInfo): string =>
  (read.blocks.get(area.sheet) ?? []).length > 1 ? (table ?? addressOf(area)) : area.sheet;
/** Does something with a table, and says which one it was when that goes wrong. */
function about<T>(name: string | undefined, take: () => T): T {
  try {
    return take();
  } catch (error) {
    if (!name || !(error instanceof Error)) throw error;
    return refuse(`${name}: ${error.message}`);
  }
}

/**
 * Rows of a table on a new sheet: those that meet a condition, in an order, or the first ones. Of
 * several tables the rows of all of them, one below the other, with where each is from.
 */
export function copy(desk: Desk, op: Fields): Made {
  const all = sourcesIn(op);
  const several = all.length > 1;
  const order = op.sort ?? op.order;
  const first = Number(op.first ?? op.top ?? op.limit);
  if (several && (order !== undefined || first >= 1))
    refuse('sort and first are for one table. Sort the new sheet with sort after this');
  const sources = all.map(({ from, where }) => {
    const block = blockIn(desk, from);
    const grid = desk.read.grids.get(block.body.sheet)!;
    const name = sourceName(desk, block);
    const found = about(several ? name : undefined, () =>
      rowsBy(grid, block, { where, sort: order }),
    );
    const rows = first >= 1 ? found.slice(0, Math.floor(first)) : found;
    if (!rows.length && !several) noneLike(desk, block, where, { optional: true });
    return { block, grid, name, rows };
  });
  if (!sources.some(({ rows }) => rows.length))
    noneLike(desk, sources[0].block, all[0].where, { optional: true });
  const namesIn = (block: BlockInfo) =>
    block.columns.map(({ name, column: own }) => name.trim() || columnName(own));
  const plain = (name: unknown) => String(name).trim().toLowerCase();
  // The columns of all of them by their names, those of the first one first.
  const known = sources.flatMap(({ block }) => namesIn(block));
  const heads = known.filter(
    (name, i) => known.findIndex((one) => plain(one) === plain(name)) === i,
  );
  const wanted = op.columns === undefined ? heads : [op.columns].flat();
  const columns = wanted.map((one) => {
    const places = sources.map(({ block }) => {
      const at = namesIn(block).findIndex((name) => plain(name) === plain(one));
      return at >= 0 ? block.columns[at].column : several ? undefined : columnNamed(block, one);
    });
    const from = places.findIndex((place) => place !== undefined);
    if (from < 0)
      return refuse(`there is no column “${String(one)}”. The columns are ${heads.join(', ')}`);
    const { block } = sources[from];
    const own = block.columns.find(({ column: number }) => number === places[from])!;
    return { head: own.name.trim() || columnName(own.column), places };
  });
  const count = sources.reduce((sum, { rows }) => sum + rows.length, 0);
  if (count * columns.length > MOST_COPIED)
    refuse(`${count} rows are too many for one copy. Take a filter with view instead`);
  const name = sheetName(desk, op.to ?? op.name ?? word(['筛选结果', 'Selection'], heads));
  // Where a row is from stands before it.
  const offset = several ? 1 : 0;
  // A formula goes along when all that it needs does. Of any other there is what it gives.
  const entryAt = (s: number, row: number, from: number | undefined, to: number): Entry => {
    if (from === undefined) return null;
    const { grid, block } = sources[s];
    const { sheet } = block.body;
    const value = grid.value(row, from);
    const formula = grid.formula(row, from);
    if (!formula) return isError(value) ? value : (kept(value) as Entry);
    let whole = !formula.includes('!') && referencesIn(formula, sheet).length > 0;
    const own = mapped(formula, sheet, (one) => {
      const at = columns.findIndex(({ places }) => places[s] === one.left);
      whole &&= one.top === row && one.bottom === row && one.left === one.right && at >= 0;
      const there = at + 1 + offset;
      return whole ? { ...one, top: to, bottom: to, left: there, right: there } : one;
    });
    if (whole) return own;
    return grid.isUnknown(row, from) || isError(value)
      ? `=${addressOf(cellAt(sheet, row, from))}`
      : (kept(value) as Entry);
  };
  const lines = sources.flatMap(({ rows }, s) => rows.map((row) => ({ s, row })));
  const entries: Entry[][] = [
    [
      ...(several ? [word(['来源', 'Source'], heads)] : []),
      ...columns.map(({ head }) => kept(head) as Entry),
    ],
    ...lines.map(({ s, row }, r) => [
      ...(several ? [kept(sources[s].name) as Entry] : []),
      ...columns.map(({ places }) => entryAt(s, row, places[s], r + 2)),
    ]),
  ];
  const width = columns.length + offset;
  const area: Area = { ...cellAt(name, 1, 1), bottom: entries.length, right: width };
  return {
    kind: 'sheet',
    ...{ name, area, entries, at: area, copied: true },
    steps: [
      { ...{ do: 'addSheet', name }, after: sources[sources.length - 1].block.body.sheet },
      ...columns.flatMap(({ places }, c) => {
        const [number] = places.flatMap((place, s) => codeOf(sources[s].block, place) ?? []);
        return number ? [style(bodyColumn(area, c + 1 + offset, 2), { number })] : [];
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
      // To SUMIFS a text is before or after another by its letters: April before March.
      else if (/^[<>]=?$/.test(SIGNS[test] ?? '') && Number.isNaN(Number(amount))) return undefined;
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
/** A table that a summary is made of, and what its groups come to. */
interface Source {
  block: BlockInfo;
  name: string;
  by: By[];
  show: Show[];
  /** Conditions as SUMIFS takes them, where it can. */
  conditions?: [number, string][];
  rows: Map<string, Cell[]>;
}
const idOf = (key: Cell[]) =>
  JSON.stringify(key.map((one) => (typeof one === 'string' ? one.trim().toLowerCase() : one)));
function sourceOf(desk: Desk, block: BlockInfo, op: Fields, where: unknown): Source {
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
  readCondition(where, block);
  const { rows } = grouped(desk.read.grids.get(block.body.sheet)!, block, {
    by: op.by,
    show: show.map(({ as, column: own }) => (own ? { as, column: columnName(own) } : as)),
    where,
  });
  return {
    ...{ block, name: sourceName(desk, block), by, show },
    conditions: criteriaOf(where, block),
    rows: new Map(rows.map((row) => [idOf(row.slice(0, by.length)), row])),
  };
}
/** The groups of one table, or of several, each in a column of its own, with formulas. */
export function summarize(desk: Desk, op: Fields): Made {
  const given = sourcesIn(op);
  const several = given.length > 1;
  const sources = given.map(({ from, where }) => {
    const block = blockIn(desk, from);
    return about(several ? sourceName(desk, block) : undefined, () =>
      sourceOf(desk, block, op, where),
    );
  });
  const [main] = sources;
  const { block, by, show } = main;
  const heads = block.columns.map(({ name }) => name);
  const found = new Map<string, Cell[]>();
  for (const { rows } of sources)
    for (const [id, row] of rows) if (!found.has(id)) found.set(id, row.slice(0, by.length));
  const groups = [...found.values()];
  if (!groups.length) noneLike(desk, block, given[0].where, { optional: true });
  if (groups.length > MOST_GROUPS)
    refuse(
      `that makes ${groups.length} groups. Group by something with fewer values, or dates by month or year`,
    );
  if (several) {
    // What only a later one has goes where it belongs: April after March.
    const order = orderOf(
      groups.map(([name]) => name),
      by.some(({ unit, column: own }) => unit || isDate(block, own)),
    );
    if (order) groups.sort((a, b) => order(a[0], b[0]));
  }
  // The columns with figures: of several tables each has one, those of the same figure together.
  const figures = show.flatMap((_, i) =>
    sources.map((source) => {
      const own = nameOf(source.show[i], source.block);
      const name = !several ? own : show.length > 1 ? `${own} ${source.name}` : source.name;
      return { source, i, name };
    }),
  );
  const named = [op.names ?? []].flat().map(String);
  const columns = [
    ...by.map(({ column: own, unit }) =>
      unit
        ? word(PERIODS[unit], heads)
        : block.columns.find((one) => one.column === own)!.name || columnName(own),
    ),
    ...figures.map(({ name }) => name),
  ].map((name, i) => named[i] || name);
  // Two columns of one name can't be told apart.
  columns.forEach((name, i) => {
    if (columns.indexOf(name) < i) columns[i] = `${name} ${i + 1}`;
  });

  const { body } = block;
  const to = op.to ?? op.name;
  const target = typeof to === 'string' && parseArea(to, body.sheet) && areaIn(desk, to, 'to');
  const onNew = target
    ? undefined
    : sheetName(desk, to ?? word([`按${columns[0]}汇总`, `By ${columns[0]}`], heads));
  const { sheet, top, left } = target || cellAt(onNew!, 1, 1);
  const total = op.total === false || groups.length < 2 ? 0 : 1;
  const [first, last] = [top + 1, top + groups.length];
  const area = { sheet, top, left, bottom: last + total, right: left + columns.length - 1 };
  if (target) {
    writable(desk, area);
    if (!desk.read.grids.get(sheet)?.isFree(area))
      refuse(
        `${addressOf(area)} isn’t free, and the summary needs that much room. Put it on a new sheet, or somewhere else`,
      );
  }
  const range = ({ body: from }: BlockInfo, own: number) =>
    `${sheet === from.sheet ? '' : sheetPrefix(from.sheet)}$${columnName(own)}$${from.top}:$${columnName(own)}$${from.bottom}`;
  const empty = word(['（空白）', '(blank)'], heads);
  const FUNCTIONS = { sum: 'SUMIFS', average: 'AVERAGEIFS', min: 'MINIFS', max: 'MAXIFS' };
  /** What stands for a group, and the conditions that its rows meet in a table. */
  const labelsOf = (key: Cell[], source: Source) =>
    source.by.map((one, k) => labelOf(key[k], one, isDate(source.block, one.column), empty));
  const pairsOf = (key: Cell[], source: Source, r: number): string =>
    [
      ...labelsOf(key, source).flatMap(({ criteria }, k) =>
        criteria(`$${columnName(left + k)}${first + r}`).map(
          (is) => `${range(source.block, source.by[k].column)},${is}`,
        ),
      ),
      ...(source.conditions ?? []).map(([own, is]) => `${range(source.block, own)},${is}`),
    ].join(',');
  /** What each figure comes to. A group that a table doesn’t have adds up to nothing there. */
  const values = groups.map((key) =>
    figures.map(({ source, i }): Cell => {
      const row = source.rows.get(idOf(key));
      if (row) return row[by.length + i];
      return ['sum', 'count'].includes(source.show[i].as) ? 0 : null;
    }),
  );
  const cells = groups.map((key, r) =>
    figures.map(({ source, i }, f): Entry => {
      const { as, column: own } = source.show[i];
      const value = values[r][f];
      if (as === 'distinct' || !source.conditions || value === null) return value;
      const pairs = pairsOf(key, source, r);
      if (as === 'count')
        return `=COUNTIFS(${pairs}${own ? `,${range(source.block, own)},"<>"` : ''})`;
      return `=${FUNCTIONS[as]}(${range(source.block, own!)},${pairs})`;
    }),
  );
  const whole: Entry[] = [
    ...by.map((_, k) => (k ? null : word(['合计', 'Total'], heads))),
    ...figures.map(({ source, i }, f): Entry => {
      const { as, column: own } = source.show[i];
      const letter = columnName(left + by.length + f);
      const all = `${letter}${first}:${letter}${last}`;
      if (as === 'sum' || as === 'count') return `=SUM(${all})`;
      if (as === 'min' || as === 'max') return `=${as.toUpperCase()}(${all})`;
      const isWhole = as === 'average' && given.every(({ where }) => !where);
      return isWhole ? `=AVERAGE(${range(source.block, own!)})` : null;
    }),
  ];
  const codes = [
    ...by.map(({ column: own, unit }) =>
      unit === 'month'
        ? 'yyyy-mm'
        : unit === 'day'
          ? 'yyyy-mm-dd'
          : unit
            ? undefined
            : codeOf(block, own),
    ),
    ...figures.map(({ source, i }) => {
      const { as, column: own } = source.show[i];
      return as === 'count' || as === 'distinct'
        ? '#,##0'
        : (codeOf(source.block, own) ?? usual(values, 0));
    }),
  ];
  const steps = (): Step[] => [
    ...(onNew
      ? [
          {
            do: 'addSheet' as const,
            name: onNew,
            after: sources[sources.length - 1].block.body.sheet,
          },
        ]
      : []),
    ...codes.flatMap((number, i) =>
      number ? [style(bodyColumn(area, left + i, first), { number })] : [],
    ),
    {
      ...{ do: 'write', ...stepOn(area) },
      cells: [
        columns.map((name) => kept(name)),
        ...groups.map((key, r) => [...labelsOf(key, main).map(({ entry }) => entry), ...cells[r]]),
        ...(total ? [whole] : []),
      ],
    },
    style(lineOf(area, top), HEADER),
    ...(total ? [style(lineOf(area, area.bottom), TOTAL)] : []),
    ...(onNew ? [{ do: 'freeze' as const, sheet: onNew, rows: 1, columns: 0 }] : []),
    { do: 'width', ...stepOn(area), to: 'fit' },
  ];
  // Excel compares texts a little otherwise. Where a formula would say something else than the
  // rows do, what they say is written.
  const trial = new Draft(desk.read);
  trial.make(steps());
  const grid = trial.read.grids.get(sheet)!;
  values.forEach((row, r) =>
    row.forEach((value, f) => {
      const [at, own] = [first + r, left + by.length + f];
      if (!grid.isUnknown(at, own) && !same(grid.value(at, own), value)) cells[r][f] = value;
    }),
  );
  return {
    kind: 'summary',
    ...{ from: block.area, by: columns.slice(0, by.length), show: columns.slice(by.length) },
    ...(several && { others: sources.slice(1).map((one) => one.block.area) }),
    ...{ area, groups: groups.length, at: area },
    ...(onNew && { onNew }),
    steps: steps(),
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

/**
 * Values that another table has for the same thing, brought to each row: what VLOOKUP is for. They
 * fill the column of that name, or make it.
 */
export function lookup(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.table ?? op.range ?? op.to);
  const source = op.from ?? op.lookup_table ?? op.source;
  const from = blockIn(desk, source ?? refuse('from is missing: say which table has the values'));
  if (from === block) refuse('from has to be another table');
  const namesIn = ({ columns }: BlockInfo) => columns.map(({ name }) => name).filter(Boolean);
  const listed = [block, from]
    .map((one) => `${addressOf(one.area)} has ${namesIn(one).join(', ')}`)
    .join('; ');
  // What both have: a name, or the names that it has here and there.
  const by = op.by ?? op.key ?? op.match_column ?? op.on;
  const pair = Array.isArray(by) ? by : Object.entries(fieldsOf(by))[0];
  const wanted = op.name ?? op.column ?? op.take ?? op.lookup_column ?? op.value;
  const plain = (name: unknown) => String(name).trim().toLowerCase();
  const shared = namesIn(block).filter(
    (name) =>
      plain(name) !== plain(wanted) && namesIn(from).some((one) => plain(one) === plain(name)),
  );
  const [own, theirs] = pair ?? (by === undefined ? [shared[0], shared[0]] : [by, by]);
  const [here, there] = [columnNamed(block, own), columnNamed(from, theirs ?? own)];
  if (!here || !there || (by === undefined && shared.length !== 1))
    return refuse(`by has to say what both have. ${listed}`);
  const take = [op.take, op.lookup_column, op.value, wanted].find(
    (one) => one !== undefined && columnNamed(from, one) !== undefined,
  );
  const value =
    columnNamed(from, take) ?? refuse(`take has to be a column of the other table. ${listed}`);
  const { body } = from;
  const { sheet } = block.body;
  const range = (number: number) =>
    `${sheet === body.sheet ? '' : sheetPrefix(body.sheet)}$${columnName(number)}$${body.top}:$${columnName(number)}$${body.bottom}`;
  const missing = op.none ?? op.missing ?? op.if_missing ?? '';
  const none = typeof missing === 'number' ? missing : `"${String(missing).replace(/"/g, '""')}"`;
  const formula = `=IFERROR(INDEX(${range(value)},MATCH($${columnName(here)}${block.body.top},${range(there)},0)),${none})`;
  const name = String(wanted ?? from.columns.find((one) => one.column === value)!.name);
  const there_is = block.columns.find((one) => plain(one.name) === plain(name));
  const found = foundIn(desk, { block, column: here }, { block: from, column: there, value });
  const format = codeOf(from, value);
  // Its cells are called what they are called by now.
  const now: Desk = { ...desk, shifts: [] };
  const made = there_is
    ? set(now, {
        range: addressOf({ ...block.body, left: there_is.column, right: there_is.column }),
        ...{ formula, format },
      })
    : column(now, {
        ...{ table: addressOf(block.area), name, formula, format },
        ...(op.before !== undefined && { before: op.before }),
        ...(op.after !== undefined && { after: op.after }),
      });
  return found.missing.length || found.several.length
    ? { ...made, found: { ...found, none: String(missing) } }
    : made;
}
/** Which of a column's names another table lacks, and of which it has rows that differ. */
function foundIn(
  desk: Desk,
  own: { block: BlockInfo; column: number },
  other: { block: BlockInfo; column: number; value: number },
): Pick<Found, 'from' | 'missing' | 'several'> {
  // As MATCH compares: capitals don't count, spaces do.
  const key = (value: Cell) => (typeof value === 'string' ? value.toLowerCase() : value);
  const rowsIn = ({ block: { body, emptyRows } }: { block: BlockInfo }) =>
    Array.from({ length: rowsOf(body) }, (_, i) => body.top + i).filter(
      (row) => !emptyRows.includes(row),
    );
  const [here, there] = [own, other].map(({ block }) => gridOf(desk, block.body.sheet));
  const known = new Map<Cell, Set<Cell>>();
  for (const row of rowsIn(other)) {
    const name = key(there.value(row, other.column));
    known.set(name, (known.get(name) ?? new Set()).add(key(there.value(row, other.value))));
  }
  const names = new Map<Cell, string>();
  for (const row of rowsIn(own)) {
    const value = here.value(row, own.column);
    if (value !== null && !names.has(key(value)))
      names.set(key(value), shownValue(value, here.format(row, own.column)));
  }
  const those = (is: (values: Set<Cell> | undefined) => boolean) =>
    [...names].filter(([name]) => is(known.get(name))).map(([, shown]) => shown);
  return {
    from: other.block.table ?? other.block.body.sheet,
    missing: those((values) => values === undefined),
    several: those((values) => (values?.size ?? 0) > 1),
  };
}
