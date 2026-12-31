// Sums, counts and averages over all rows of a block, in groups or not, and rows by a condition.
import { placeInTime } from './calendar';
import type { Grid } from './grid';
import { plainly } from './labels';
import { dateIn, isDateFormat, isoOf, partsOf } from './numbers';
import type { BlockInfo } from './profile';
import { columnName, columnNumber } from './refs';
import { isError, type Cell } from './types';

export const SUMS = [...(['sum', 'average', 'count', 'min', 'max', 'distinct'] as const)];
export type Sum = (typeof SUMS)[number];
export const UNITS = [...(['year', 'quarter', 'month', 'day'] as const)];
export type Unit = (typeof UNITS)[number];

export interface Show {
  as: Sum;
  /** None for a count of rows. */
  column?: number;
}
export interface By {
  column: number;
  /** For dates. */
  unit?: Unit;
}
export interface Condition {
  column: number;
  meets: (value: Cell) => boolean;
}

/** The letters and numbers of a name, and its sign for a share. */
const spelled = (name: string) => plainly(name).replace(/[^\p{L}\p{N}%]/gu, '');
/** “Revenue” of “Revenue ($)”. */
const unitless = (name: string) => name.replace(/\s*[(（[【][^()（）[\]【】]*[)）\]】]\s*$/, '');
/**
 * The column of a block that a name or a letter means. A name may have other punctuation, or lack
 * its unit, where only one column is like that.
 */
export function columnNamed(
  { columns }: { columns: { name: string; column: number }[] },
  name: unknown,
): number | undefined {
  if (typeof name !== 'string' && typeof name !== 'number') return undefined;
  const wanted = plainly(String(name));
  const own = columns.find((one) => one.name && plainly(one.name) === wanted);
  if (own) return own.column;
  const letter = /^(?:column\s+)?([a-z]{1,3})(?:\d+)?(?::\1(?:\d+)?)?$/i.exec(String(name).trim());
  const column = letter && columnNumber(letter[1]);
  if (column && columns.some((one) => one.column === column)) return column;
  // “-Revenue” is an order, and no other way to write the name.
  const letters = /^[\p{L}\p{N}]/u.test(wanted) ? spelled(wanted) : '';
  for (const form of [spelled, (one: string) => spelled(unitless(one))]) {
    const alike = letters ? columns.filter((one) => form(one.name) === letters) : [];
    if (alike.length === 1) return alike[0].column;
  }
  return undefined;
}
const columnsOf = ({ columns }: BlockInfo) =>
  columns.map(({ name, column }) => name || columnName(column)).join(', ');
/** “Date” for the only column of dates, whatever it is called. */
function datesIn(block: BlockInfo, name: unknown): number | undefined {
  const dates = block.columns.filter(({ kind }) => kind === 'date');
  return dates.length === 1 && /^(?:dates?|days?|time|日期|时间|月份?)$/i.test(String(name).trim())
    ? dates[0].column
    : undefined;
}
function needed(block: BlockInfo, name: unknown): number {
  const column = columnNamed(block, name) ?? datesIn(block, name);
  if (column === undefined)
    throw new Error(`there is no column “${String(name)}”. The columns are ${columnsOf(block)}`);
  return column;
}

/** Reads “sum Revenue”, “average of Price” or “count”. */
export function readShow(words: unknown, block: BlockInfo): Show | undefined {
  const { column: own, as } = (typeof words === 'object' && words ? words : {}) as Record<
    string,
    unknown
  >;
  const text = own === undefined ? String(words ?? '') : `${String(as ?? 'sum')} ${String(own)}`;
  const found =
    /^\s*(sum|total|average|avg|mean|count|number|minimum|min|maximum|max|distinct|unique)\s*(?:of\s+)?(.*)$/i.exec(
      text,
    );
  if (!found) return undefined;
  const NAMES: Record<string, Sum> = {
    ...{ total: 'sum', avg: 'average', mean: 'average', number: 'count', minimum: 'min' },
    ...{ maximum: 'max', unique: 'distinct' },
  };
  const word = found[1].toLowerCase();
  const how = NAMES[word] ?? (word as Sum);
  const name = found[2].replace(/^[([]|[)\]]$/g, '').trim();
  if (!name || /^rows?$/i.test(name)) return how === 'count' ? { as: how } : undefined;
  const column = columnNamed(block, name);
  return column === undefined ? undefined : { as: how, column };
}
/** Reads “Region”, “Date by month” or {"column":"Date","unit":"month"}. */
export function readBy(words: unknown, block: BlockInfo): By {
  const { column: own, unit } = (typeof words === 'object' && words ? words : {}) as Record<
    string,
    unknown
  >;
  const text = own === undefined ? String(words ?? '') : String(own);
  const whole = columnNamed(block, text);
  if (whole !== undefined && !UNITS.includes(unit as Unit)) return { column: whole };
  const found = /^(.*?)\s*(?:by|per|\(|,)?\s*(year|quarter|month|day)s?\)?\s*$/i.exec(text);
  const column =
    whole ?? (found ? (columnNamed(block, found[1]) ?? datesIn(block, found[1])) : undefined);
  if (column === undefined) return { column: needed(block, text) };
  return { column, unit: (found && whole === undefined ? found[2].toLowerCase() : unit) as Unit };
}

/** The same as Excel sees it: without a difference of case. */
const keyOf = (value: Cell) =>
  typeof value === 'string' ? `"${value.toLowerCase()}` : String(value);
/** A number that a condition is held against: a date is one, too. */
function amount(value: unknown): number | undefined {
  if (typeof value === 'number') return value;
  if (typeof value !== 'string') return undefined;
  const date = dateIn(value);
  if (date && 'value' in date) return date.value;
  const plain = Number(value.replace(/,/g, ''));
  return value.trim() && !Number.isNaN(plain) ? plain : undefined;
}

/** The tests of a condition, by the words and signs that models have for them. */
const TESTS: Record<string, string> = {
  ...{ is: 'is', '=': 'is', '==': 'is', eq: 'is', equal: 'is', equals: 'is', 'equal to': 'is' },
  ...{ in: 'is', not: 'not', '<>': 'not', '!=': 'not', '≠': 'not', ne: 'not', 'is not': 'not' },
  ...{ isnot: 'not', 'not equal': 'not', 'not equal to': 'not', 'not in': 'not' },
  ...{ contains: 'contains', contain: 'contains', includes: 'contains', containing: 'contains' },
  ...{ '<': 'below', lt: 'below', below: 'below', under: 'below', 'less than': 'below' },
  ...{ '>': 'above', gt: 'above', above: 'above', over: 'above', 'greater than': 'above' },
  ...{ 'more than': 'above', before: 'below', after: 'above', since: 'from', until: 'to' },
  ...{ '>=': 'from', '≥': 'from', gte: 'from', ge: 'from', from: 'from', 'at least': 'from' },
  ...{ '<=': 'to', '≤': 'to', lte: 'to', le: 'to', to: 'to', 'at most': 'to', min: 'from' },
  ...{ max: 'to', between: 'between', blank: 'blank', empty: 'blank', error: 'error' },
};
/**
 * Conditions as they are said here. {"column":"Amount","is":"below","value":0} and
 * {"column":"Amount","is":"< 0"} are both {"column":"Amount","below":0}.
 */
export function plainWhere(where: unknown): Record<string, unknown>[] {
  const all = [where ?? []].flat().map((one): Record<string, unknown> => {
    // “Amount > 100”
    const [, name, sign, limit] =
      typeof one === 'string' ? (/^(.+?)\s*(<=|>=|<>|!=|≤|≥|≠|=|<|>)\s*(.+)$/.exec(one) ?? []) : [];
    if (name) return { column: name, op: sign, value: limit.replace(/^["'](.*)["']$/, '$1') };
    return (typeof one === 'object' && one ? one : {}) as Record<string, unknown>;
  });
  return all.flatMap((given) => {
    if (!Object.keys(given).length) return [];
    const { column, value, op, operator, ...others } = given;
    const found: Record<string, unknown> = { column };
    const put = (word: string, wanted: unknown) => {
      const test = TESTS[word.trim().toLowerCase()] ?? word;
      if (test === 'between' && Array.isArray(wanted)) [found.from, found.to] = wanted;
      else if (test !== 'between') found[test] = wanted;
    };
    let rest = value;
    const sign = op ?? operator;
    if (typeof sign === 'string') {
      put(sign, value ?? true);
      rest = undefined;
    }
    for (const [word, wanted] of Object.entries(others)) {
      const text = typeof wanted === 'string' ? wanted.trim() : '';
      const [, before, after] = /^(<=|>=|<>|!=|≤|≥|≠|<|>)\s*(.+)$/.exec(text) ?? [];
      const test = TESTS[text.toLowerCase()];
      if (word === 'is' && before) put(before, after);
      else if (word === 'is' && test && rest !== undefined) {
        put(text, rest);
        rest = undefined;
      } else if (word === 'is' && (test === 'blank' || test === 'error') && rest === undefined)
        put(text, true);
      else put(word, wanted);
    }
    if (rest !== undefined && Object.keys(found).length < 2) found.is = rest;
    // “is January, to June”: from the one to the other.
    if (found.is !== undefined && found.to !== undefined && found.from === undefined) {
      const { is, ...others } = found;
      return [{ ...others, from: is }];
    }
    return [found];
  });
}

/** Reads which rows are meant: one condition, or several that all have to be met. */
export function readCondition(where: unknown, block: BlockInfo): Condition[] | undefined {
  if (where === undefined || where === null) return undefined;
  return plainWhere(where).map((given): Condition => {
    const column = needed(block, given.column);
    const tests: ((value: Cell) => boolean)[] = [];
    const same = (wanted: unknown) => {
      const all = [wanted].flat();
      return (value: Cell) =>
        all.some((other) => {
          if (typeof value === 'number') return amount(other) === value;
          return value !== null && plainly(String(value)) === plainly(String(other));
        });
    };
    if (given.is !== undefined) tests.push(same(given.is));
    if (given.not !== undefined) {
      const is = same(given.not);
      tests.push((value) => !is(value));
    }
    if (typeof given.contains === 'string') {
      const part = plainly(given.contains);
      tests.push((value) => value !== null && plainly(String(value)).includes(part));
    }
    if (typeof given.blank === 'boolean')
      tests.push((value) => (value === null || String(value).trim() === '') === given.blank);
    if (typeof given.error === 'boolean') tests.push((value) => isError(value) === given.error);
    const LIMITS: [string, (value: number, limit: number) => boolean][] = [
      ['above', (value, limit) => value > limit],
      ['below', (value, limit) => value < limit],
      ['from', (value, limit) => value >= limit],
      ['to', (value, limit) => value <= limit],
    ];
    for (const [name, holds] of LIMITS) {
      if (given[name] === undefined || given[name] === null) continue;
      const limit = amount(given[name]);
      // Months, quarters and days of the week can be texts, and have their order.
      const place = placeInTime(given[name] as Cell);
      if (limit !== undefined)
        tests.push((value) => typeof value === 'number' && holds(value, limit));
      else if (place)
        tests.push((value) => {
          const own = placeInTime(value);
          return own?.of === place.of && holds(own.at, place.at);
        });
      else throw new Error(`${name} needs a number or a date, and not “${String(given[name])}”`);
    }
    if (!tests.length)
      throw new Error(
        'where needs one of is, not, contains, blank, error, above, below, from and to beside its column',
      );
    return { column, meets: (value) => tests.every((test) => test(value)) };
  });
}
/** The rows of a block's body that meet all conditions. */
export function rowsWhere(
  grid: Grid,
  { body, emptyRows }: BlockInfo,
  conditions: Condition[] = [],
): number[] {
  const rows: number[] = [];
  for (let row = body.top; row <= body.bottom; row++)
    if (
      !emptyRows.includes(row) &&
      conditions.every(({ column, meets }) => meets(grid.value(row, column)))
    )
      rows.push(row);
  return rows;
}

/** The rows of a block that meet a condition, in the order that is asked for. */
export function rowsBy(
  grid: Grid,
  block: BlockInfo,
  { where, sort }: { where?: unknown; sort?: unknown },
): number[] {
  let rows = rowsWhere(grid, block, readCondition(where, block));
  for (const one of [sort ?? []].flat().reverse()) {
    const { name, down } = readOrder(one, (words) => columnNamed(block, words) !== undefined);
    const column = columnNamed(block, name);
    if (column === undefined) throw new Error(`there is no column “${name}” to sort by`);
    rows = inOrder(rows, (row) => grid.value(row, column), down);
  }
  return rows;
}

/** Reads an order: “Amount”, “-Amount”, “Amount descending” or {"column":"Amount","descending":true}. */
export function readOrder(
  given: unknown,
  isName: (name: string) => boolean = () => false,
): { name: string; down: boolean } {
  const own = (typeof given === 'object' && given ? given : { column: given }) as Record<
    string,
    unknown
  >;
  const words = String(own.column ?? own.by ?? '').trim();
  // “Revenue descending” says both, unless a column is called so.
  const found = isName(words)
    ? undefined
    : (/^(-)\s*(.+)$/.exec(words)?.slice(1) ??
      /^(.*?)\s*[,(]?\s*(desc(?:ending)?|asc(?:ending)?|降序|升序|从大到小|从小到大)\)?$/i
        .exec(words)
        ?.slice(1)
        .reverse());
  const [how, name = words] = found ?? [];
  const down =
    own.descending === true ||
    own.down === true ||
    /^(?:-|desc|降|从大)/i.test(String(own.order ?? own.direction ?? how ?? ''));
  return { name, down };
}
const rankOf = (value: Cell) =>
  value === null
    ? 4
    : isError(value)
      ? 3
      : typeof value === 'boolean'
        ? 2
        : typeof value === 'string'
          ? 1
          : 0;
/** Puts rows in order as Excel does: numbers, texts, TRUE and FALSE, errors, and empty ones last. */
export function inOrder<T>(rows: T[], valueOf: (row: T) => Cell, down: boolean): T[] {
  return [...rows].sort((one, other) => {
    const [a, b] = [valueOf(one), valueOf(other)];
    if (a === null || b === null) return rankOf(a) - rankOf(b);
    const by =
      rankOf(a) - rankOf(b) ||
      (typeof a === 'string'
        ? a.toLowerCase().localeCompare(String(b).toLowerCase())
        : Number(a) - Number(b));
    return down ? -by : by;
  });
}

/** A date as the period it is in: 2026, 2026-Q1, 2026-03 or 2026-03-05. */
export function periodOf(value: number, unit: Unit): string {
  const { year, month } = partsOf(value);
  if (unit === 'year') return String(year);
  if (unit === 'quarter') return `${year}-Q${Math.ceil(month / 3)}`;
  return isoOf(Math.floor(value)).slice(0, unit === 'month' ? 7 : 10);
}
function summed(values: Cell[], as: Sum): Cell {
  const error = values.find(isError);
  if (error && as !== 'count' && as !== 'distinct') return error;
  const numbers = values.filter((value): value is number => typeof value === 'number');
  const tidy = (value: number) => Number(value.toPrecision(12));
  switch (as) {
    case 'count':
      return values.filter((value) => value !== null).length;
    case 'distinct':
      return new Set(values.filter((value) => value !== null).map(keyOf)).size;
    case 'sum':
      return tidy(numbers.reduce((sum, one) => sum + one, 0));
    case 'average':
      return numbers.length
        ? tidy(numbers.reduce((sum, one) => sum + one, 0) / numbers.length)
        : null;
    case 'min':
      return numbers.length ? numbers.reduce((a, b) => Math.min(a, b)) : null;
    case 'max':
      return numbers.length ? numbers.reduce((a, b) => Math.max(a, b)) : null;
  }
}

export interface Query {
  by?: unknown;
  show?: unknown;
  where?: unknown;
}
/** How names that have an order of their own follow each other: periods, numbers and months. */
export function orderOf(
  names: Cell[],
  arePeriods = false,
): ((one: Cell, other: Cell) => number) | undefined {
  const some = [...new Set(names.filter((name) => name !== null))];
  const last = (one: Cell, other: Cell) => Number(one === null) - Number(other === null);
  const times = new Map(some.map((name) => [name, placeInTime(name)]));
  const [first] = times.values();
  if (first && [...times.values()].every((one) => one?.of === first.of))
    return (one, other) =>
      last(one, other) ||
      (one === null || other === null ? 0 : times.get(one)!.at - times.get(other)!.at);
  if (!arePeriods && !(some.length && some.every((name) => typeof name === 'number')))
    return undefined;
  return (one, other) =>
    last(one, other) ||
    (typeof one === 'number' && typeof other === 'number'
      ? one - other
      : String(one).localeCompare(String(other)));
}
/** Rows of a block put together: a row for each group, the largest first, or periods as they come. */
export function grouped(
  grid: Grid,
  block: BlockInfo,
  query: Query,
  /** Spellings that only differ in spaces, case or width are one group. To Excel they aren’t. */
  together = false,
): { headers: string[]; rows: Cell[][]; left?: string; largestFirst: boolean } {
  const by = [query.by ?? []].flat().map((one) => readBy(one, block));
  const left: string[] = [];
  const show = [query.show ?? 'count'].flat().flatMap((one): Show[] => {
    const read = readShow(one, block);
    if (read) return [read];
    // A sum of nothing in particular is one of all numbers.
    const numbers = block.columns.filter(
      ({ kind, column }) => kind === 'number' && !by.some((own) => own.column === column),
    );
    const every = numbers.flatMap(({ name }) => readShow(`${String(one)} ${name}`, block) ?? []);
    if (/^\s*[a-z]+\s*$/i.test(String(one)) && every.length) return every;
    left.push(`“${typeof one === 'string' ? one : JSON.stringify(one)}”`);
    return [];
  });
  if (!show.length)
    throw new Error(
      `${left.join(' and ')} isn’t one of sum, average, count, min, max or distinct of a column. The columns are ${columnsOf(block)}`,
    );
  const nameOf = (column: number) =>
    block.columns.find((one) => one.column === column)?.name || columnName(column);
  const groups = new Map<string, { key: Cell[]; rows: number[] }>();
  const spelled = new Map<string, Map<string, number>>();
  for (const row of rowsWhere(grid, block, readCondition(query.where, block))) {
    const key = by.map(({ column, unit }) => {
      const value = grid.value(row, column);
      return unit && typeof value === 'number' ? periodOf(value, unit) : value;
    });
    if (together)
      key.forEach((value, i) => {
        if (typeof value !== 'string') return;
        const all = spelled.get(plainly(value)) ?? new Map<string, number>();
        all.set(value, (all.get(value) ?? 0) + 1);
        spelled.set(plainly(value), all);
        key[i] = plainly(value);
      });
    const id = JSON.stringify(key.map(keyOf));
    const group = groups.get(id);
    if (group) group.rows.push(row);
    else groups.set(id, { key, rows: [row] });
  }
  if (!by.length && !groups.size) groups.set('', { key: [], rows: [] });
  const dated = by.map(
    ({ column }) => block.columns.find((one) => one.column === column)?.kind === 'date',
  );
  // Of several spellings the most common one stands for all, without stray spaces.
  const plainest = (all: Map<string, number>) =>
    [...all]
      .sort((a, b) => b[1] - a[1])[0][0]
      .trim()
      .replace(/\s+/g, ' ');
  const shownKey = (value: Cell): Cell => {
    const all = together && typeof value === 'string' ? spelled.get(value) : undefined;
    return all ? plainest(all) : value;
  };
  const rows = [...groups.values()].map(({ key, rows: own }) => [
    ...key.map((value, i) =>
      dated[i] && typeof value === 'number' && isDateFormat(grid.format(own[0], by[i].column))
        ? isoOf(value)
        : shownKey(value),
    ),
    ...show.map(({ as, column }) =>
      column === undefined
        ? own.length
        : summed(
            own.map((row) => grid.value(row, column)),
            as,
          ),
    ),
  ]);
  // Those without a name come last, and periods, numbers and months in their order.
  const order = by.length
    ? orderOf(
        rows.map(([key]) => key),
        by.some(({ unit }, i) => unit || dated[i]),
      )
    : undefined;
  const figureIn = (row: Cell[]) => Number(row[by.length]) || 0;
  const last = (row: Cell[]) => Number(by.length > 0 && row[0] === null);
  rows.sort((a, b) => (order ? order(a[0], b[0]) : last(a) - last(b)) || figureIn(b) - figureIn(a));
  const merged = [...spelled.values()]
    .filter(({ size }) => size > 1)
    .map((all) => {
      const name = plainest(all);
      const others = [...all.keys()].filter((one) => one !== name).map((one) => `“${one}”`);
      return `${name} also stands for ${others.join(' and ')}, which ${others.length > 1 ? 'are' : 'is'} in its figures`;
    });
  return {
    headers: [
      ...by.map(({ column, unit }) => (unit ? `${nameOf(column)} by ${unit}` : nameOf(column))),
      ...show.map(({ as, column }) => (column === undefined ? 'count' : `${as} ${nameOf(column)}`)),
    ],
    rows,
    largestFirst: !order && by.length > 0 && rows.length > 1,
    ...((left.length > 0 || merged.length > 0) && {
      left: [
        ...(left.length
          ? [`${left.join(' and ')} isn’t in it: the columns are ${columnsOf(block)}`]
          : []),
        ...merged,
      ].join('\n'),
    }),
  };
}
