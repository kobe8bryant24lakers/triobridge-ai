// What stands on a sheet: its tables with their header, body and total row, what all rows of a
// column say of it, and what looks wrong there.
import type { Grid } from './grid';
import { plainly } from './labels';
import { dateIn, isDateFormat, numberIn } from './numbers';
import { cellAt, contains, parseArea, referencesIn, relativeTo, type Area } from './refs';
import { isError, type Cell, type SheetInfo } from './types';

export type ColumnKind = 'number' | 'date' | 'text' | 'yes or no' | 'mixed' | 'empty';
export interface Column {
  column: number;
  name: string;
  kind: ColumnKind;
  /** Cells with something in them, and the rows without. */
  filled: number;
  blanks: number[];
  min?: number;
  max?: number;
  sum?: number;
  /** Different values, and the most common ones with how often they are there. */
  distinct: number;
  values: [Cell, number][];
  /** Number formats of what is filled, the most common first. */
  formats: [code: string, count: number][];
  /** The formula most of its cells have, as it stands in `row`. */
  formula?: { text: string; row: number; count: number };
  /** Rows of errors, of texts that are numbers or dates, and of texts with stray spaces. */
  errors: number[];
  numbersAsText: number[];
  datesAsText: number[];
  spaces: number[];
  /** Labels that differ only in case, spaces or width: the most common one, and the others. */
  variants: { to: string; from: string[] }[];
  /** Rows with a value among formulas, and with another formula than the others. */
  constants: number[];
  odd: number[];
}
export interface BlockInfo {
  /** All of it, the title too. */
  area: Area;
  title?: string;
  header?: number;
  body: Area;
  /** The first row of totals. There may be others below it, down to the end of the block. */
  total?: number;
  /** The native table it is, and its own cells: totals may stand right below them. */
  table?: string;
  native?: Area;
  columns: Column[];
  /** Rows that repeat an earlier one, and rows with nothing in them. */
  duplicates: number[];
  emptyRows: number[];
}

/** The parts of an area that have something in them, cut at empty rows and columns. */
function partsOf(grid: Grid, area: Area): Area[] {
  const { sheet, top, left, bottom, right } = area;
  const rowIsEmpty = (row: number) => grid.isFree({ sheet, top: row, bottom: row, left, right });
  const columnIsEmpty = (column: number) =>
    grid.isFree({ sheet, top, bottom, left: column, right: column });
  const runs = (from: number, to: number, isEmpty: (at: number) => boolean) => {
    const found: [number, number][] = [];
    for (let at = from; at <= to; at++) {
      if (isEmpty(at)) continue;
      const last = found[found.length - 1];
      if (last && last[1] === at - 1) last[1] = at;
      else found.push([at, at]);
    }
    return found;
  };
  const columns = runs(left, right, columnIsEmpty);
  if (!columns.length) return [];
  if (columns.length > 1)
    return columns.flatMap(([from, to]) => partsOf(grid, { ...area, left: from, right: to }));
  const rows = runs(top, bottom, rowIsEmpty);
  const own = { ...area, left: columns[0][0], right: columns[0][1] };
  if (rows.length > 1)
    return rows.flatMap(([from, to]) => partsOf(grid, { ...own, top: from, bottom: to }));
  return [{ ...own, top: rows[0][0], bottom: rows[0][1] }];
}

const count = (grid: Grid, row: number, { left, right }: Area) => {
  let filled = 0;
  for (let column = left; column <= right; column++) if (!grid.isEmpty(row, column)) filled++;
  return filled;
};
const TOTAL =
  /^\s*(?:grand\s+|sub)?total(?:s|en)?\b|^\s*sum\s*$|合\s*计|总\s*计|小\s*计|总\s*和|合\s*計|總\s*計/i;
/** A formula for a figure of many cells. */
export const FIGURE = /^=\s*(?:SUM|SUBTOTAL|AVERAGE|MEDIAN|MAX|MIN|COUNTA?)\s*\(/i;
/** Whether a row has figures of what stands above it: sums, averages and the like. */
function isTotal(grid: Grid, row: number, { sheet, left, right }: Area): boolean {
  let label: Cell = null;
  for (let column = left; column <= right; column++) {
    label ??= grid.value(row, column);
    const formula = grid.formula(row, column);
    if (!formula || !FIGURE.test(formula)) continue;
    const isAbove = (one: Area) =>
      one.sheet === sheet && one.left <= column && one.right >= column && one.bottom < row;
    if (formula.includes('[') || referencesIn(formula, sheet).some(isAbove)) return true;
  }
  return typeof label === 'string' && TOTAL.test(label);
}
/** Years, and dates such as the months of a year. */
const isPeriod = (grid: Grid, row: number, column: number) => {
  const value = grid.value(row, column);
  return (
    typeof value === 'number' &&
    ((Number.isInteger(value) && value >= 1990 && value <= 2100) ||
      isDateFormat(grid.format(row, column)))
  );
};
const isText = (value: Cell) => typeof value === 'string' && !isError(value);

/** Whether a row names the columns below it. */
function isHeader(grid: Grid, row: number, area: Area): boolean {
  const { left, right, bottom } = area;
  if (row >= bottom) return false;
  const width = right - left + 1;
  const filled = count(grid, row, area);
  if (filled < Math.max(1, Math.ceil(width * 0.6))) return false;
  const names = new Set<string>();
  let periods = 0;
  let telling = false;
  // Names that come again below, word for word or not quite.
  let again = 0;
  let alike = 0;
  for (let column = left; column <= right; column++) {
    const value = grid.value(row, column);
    if (value === null) continue;
    if (grid.formula(row, column) && !isText(value)) return false;
    if (isPeriod(grid, row, column)) periods++;
    else if (!isText(value)) return false;
    const name = String(value).trim().toLowerCase();
    if (names.has(name)) return false;
    names.add(name);
    // The cells below are of another kind, or at least don't say the same.
    const below: Cell[] = [];
    for (let at = row + 1; at <= Math.min(bottom, row + 40); at++)
      below.push(grid.value(at, column));
    const others = below.filter((one) => one !== null);
    const same = others.filter((one) => isText(one) && String(one).trim().toLowerCase() === name);
    if (same.some((one) => String(one).trim() === String(value).trim())) again++;
    else if (same.length) alike++;
    if (isText(value) && others.some((one) => typeof one === 'number')) telling = true;
  }
  // A list whose first line comes again has no names. Above numbers a column may be called like
  // what it marks: “Late”, with “late” in some rows.
  if (telling ? again * 2 >= filled : again + alike) return false;
  if (periods) return periods >= filled - 1 && filled > 1;
  // A list of texts has a header when its first row is as full as any and says something else.
  return telling || (width > 1 && filled === width) || (width === 1 && bottom - row > 2);
}

/** Names of columns whose digits are no amounts. */
export const CODES =
  /编号|单号|号码|电话|手机|邮编|代码|身份证|账号|学号|工号|\b(?:id|no\.?|code|sku|zip|post(?:al)?\s?code|phone|mobile|tel|account|serial)\b/i;
const MOST_VALUES = 5000;

function columnOf(
  grid: Grid,
  column: number,
  { header, body }: Pick<BlockInfo, 'header' | 'body'>,
): Column {
  const found: Column = {
    ...{ column, name: '', kind: 'empty', filled: 0, blanks: [], distinct: 0, values: [] },
    ...{ formats: [], errors: [], numbersAsText: [], datesAsText: [], spaces: [], variants: [] },
    ...{ constants: [], odd: [] },
  };
  if (header !== undefined) found.name = String(grid.value(header, column) ?? '').trim();
  const kinds = new Map<ColumnKind, number>();
  const values = new Map<Cell, number>();
  const formats = new Map<string, number>();
  const patterns = new Map<string, { row: number; count: number }>();
  const patternAt = new Map<number, string>();
  let [min, max, sum] = [Infinity, -Infinity, 0];
  const add = <K>(map: Map<K, number>, key: K) => map.set(key, (map.get(key) ?? 0) + 1);
  for (let row = body.top; row <= body.bottom; row++) {
    const value = grid.value(row, column);
    const formula = grid.formula(row, column);
    if (formula) {
      const pattern = relativeTo(formula, row, column);
      patternAt.set(row, pattern);
      const known = patterns.get(pattern);
      if (known) known.count++;
      else patterns.set(pattern, { row, count: 1 });
    }
    if (value === null) {
      if (!formula) found.blanks.push(row);
      continue;
    }
    found.filled++;
    if (values.size < MOST_VALUES || values.has(value)) add(values, value);
    if (isError(value)) {
      found.errors.push(row);
      continue;
    }
    if (typeof value === 'number') {
      const code = grid.format(row, column);
      add(formats, code);
      add(kinds, isDateFormat(code) ? 'date' : 'number');
      [min, max, sum] = [Math.min(min, value), Math.max(max, value), sum + value];
    } else if (typeof value === 'boolean') add(kinds, 'yes or no');
    else {
      if (value !== value.trim() || /\s{2,}|[\u00a0\u3000]/.test(value)) found.spaces.push(row);
      if (numberIn(value)) found.numbersAsText.push(row);
      else if (dateIn(value)) found.datesAsText.push(row);
      add(kinds, 'text');
    }
  }
  const [main] = [...kinds].sort((a, b) => b[1] - a[1]);
  // Texts that are all numbers or dates make a column of those.
  const texts = kinds.get('text') ?? 0;
  const asText = Math.max(found.numbersAsText.length, found.datesAsText.length);
  const known = found.filled - found.errors.length;
  if (main)
    found.kind =
      main[0] === 'text' && asText > known * 0.6 && !CODES.test(found.name)
        ? 'text'
        : main[1] >= known * 0.6
          ? main[0]
          : 'mixed';
  const amounts = found.kind === 'number' || found.kind === 'date' || asText >= texts * 0.6;
  if (!amounts || CODES.test(found.name)) found.numbersAsText = found.datesAsText = [];
  if (found.kind === 'number') found.datesAsText = [];
  if (min <= max) {
    [found.min, found.max] = [min, max];
    if (found.kind !== 'date') found.sum = Number(sum.toPrecision(15));
  }
  found.distinct = values.size;
  found.values = [...values].sort((a, b) => b[1] - a[1]).slice(0, 12);
  found.formats = [...formats].sort((a, b) => b[1] - a[1]);
  const [pattern] = [...patterns].sort((a, b) => b[1].count - a[1].count);
  if (pattern) {
    const [own, { row, count: same }] = pattern;
    found.formula = { text: grid.formula(row, column)!, row, count: same };
    if (same >= Math.max(2, found.filled * 0.5))
      for (let at = body.top; at <= body.bottom; at++) {
        if (grid.isEmpty(at, column)) continue;
        if (!patternAt.has(at)) found.constants.push(at);
        else if (patternAt.get(at) !== own) found.odd.push(at);
      }
  }
  // Labels come again. In a column of names or remarks nothing is a variant of anything.
  if (found.kind === 'text' || found.kind === 'mixed') {
    const alike = new Map<string, [string, number][]>();
    for (const [value, times] of values)
      if (isText(value)) {
        const same = alike.get(plainly(value)) ?? [];
        same.push([value as string, times]);
        alike.set(plainly(value), same);
      }
    found.variants = [...alike.values()]
      .filter((spellings) => spellings.length > 1)
      .map((spellings) => {
        // The most common spelling, never with a stray space, however many have one. Of several
        // that are as common the one written as a name.
        const counts = new Map<string, number>();
        for (const [text, times] of spellings) {
          const own = text.replace(/\s+/g, ' ').trim();
          counts.set(own, (counts.get(own) ?? 0) + times);
        }
        const looks = (text: string) => (/^(?:\p{Lu}\p{Ll}|[^\p{L}])/u.test(text) ? 0 : 1);
        const split = (text: string) => Number(/\p{Script=Han} \p{Script=Han}/u.test(text));
        const [[to]] = [...counts].sort(
          ([a, some], [b, others]) => split(a) - split(b) || others - some || looks(a) - looks(b),
        );
        const others = spellings.filter(([text]) => text !== to);
        others.sort((a, b) => b[1] - a[1] || +(a[0] !== a[0].trim()) - +(b[0] !== b[0].trim()));
        return { to, from: others.map(([text]) => text) };
      });
  }
  return found;
}

function blockOf(grid: Grid, own: Area, table?: SheetInfo['tables'][number]): BlockInfo {
  let area = own;
  // Totals that somebody has written below a native table go with it.
  if (table && !table.totals && !isTotal(grid, own.bottom, own))
    while (isTotal(grid, area.bottom + 1, own)) area = { ...area, bottom: area.bottom + 1 };
  const { sheet, left, right, bottom } = area;
  let { top } = area;
  let title: string | undefined;
  if (!table && right > left) {
    // Single texts over a table are its title, an empty row below them or not.
    const titles: string[] = [];
    let at = top;
    for (; at < bottom; at++) {
      const filled = count(grid, at, area);
      const value = grid.value(at, left);
      if (filled === 1 && isText(value)) titles.push(String(value).trim());
      else if (filled || !titles.length) break;
    }
    if (titles.length && count(grid, at, area) > 1) [title, top] = [titles.join(' / '), at];
  }
  const header = table || isHeader(grid, top, { ...area, top }) ? top : undefined;
  const first = header === undefined ? top : top + 1;
  let last = bottom;
  let total: number | undefined;
  if (table?.totals) total = last--;
  else while (last > first && isTotal(grid, last, area)) total = last--;
  const body: Area = { sheet, top: Math.min(first, last), left, bottom: last, right };
  const info = { header, body };
  const columns: Column[] = [];
  for (let column = left; column <= right; column++) columns.push(columnOf(grid, column, info));
  const duplicates: number[] = [];
  const emptyRows: number[] = [];
  const seen = new Set<string>();
  for (let row = body.top; row <= body.bottom; row++) {
    const cells = columns.map(({ column }) => {
      const value = grid.value(row, column);
      return isText(value) ? plainly(value) : value;
    });
    if (cells.every((value) => value === null)) {
      emptyRows.push(row);
      continue;
    }
    const all = JSON.stringify(cells);
    if (seen.has(all) && columns.length > 1) duplicates.push(row);
    seen.add(all);
  }
  return {
    area,
    ...(title && { title }),
    ...(header !== undefined && { header }),
    body,
    ...(total && { total }),
    ...(table && { table: table.name, native: own }),
    columns: columns.map((column) => ({
      ...column,
      blanks: column.blanks.filter((row) => !emptyRows.includes(row)),
    })),
    duplicates,
    emptyRows,
  };
}

/** Whether what stands below an empty row goes on with the table above it. */
function goesOn(grid: Grid, above: Area, below: Area): boolean {
  if (below.top - above.bottom > 2 || below.left < above.left || below.right > above.right)
    return false;
  if (above.bottom === above.top || isHeader(grid, below.top, below)) return false;
  let same = 0;
  let compared = 0;
  for (let column = above.left; column <= above.right; column++) {
    const [one, other] = [grid.value(above.bottom, column), grid.value(below.top, column)];
    if (one === null || other === null) continue;
    compared++;
    if (typeof one === typeof other) same++;
  }
  // An amount may be a text among numbers: that is one of the things to tidy.
  return same > 0 && same >= compared * 0.6 && (compared > 1 || above.right === above.left);
}

/** The blocks on a sheet, from top to bottom. */
export function blocksOn(
  grid: Grid,
  { tables, pivots = [] }: Pick<SheetInfo, 'tables' | 'pivots'>,
): BlockInfo[] {
  const { sheet } = grid.area;
  const own = tables.flatMap((table) => {
    const area = parseArea(table.range, sheet);
    return area ? [{ table, area }] : [];
  });
  const natives = own.map(({ table, area }) => blockOf(grid, area, table));
  const covered = [
    ...natives.map(({ area }) => area),
    ...pivots.map((range) => parseArea(range, sheet)!),
  ];
  // What is left once those are taken out, even where it stands right beside them.
  const rest = covered.length
    ? grid.part(
        (row, column) => !covered.some((area) => contains(area, cellAt(sheet, row, column))),
      )
    : grid;
  const parts = partsOf(rest, rest.area);
  const joined: Area[] = [];
  for (const part of parts) {
    const before = joined.findIndex((one) => one.bottom < part.top && goesOn(grid, one, part));
    // A title stands over its table with an empty row between.
    const over = joined.findIndex(
      (one) =>
        one.top === one.bottom &&
        one.left === one.right &&
        part.top - one.bottom === 2 &&
        one.left === part.left &&
        part.right > part.left,
    );
    const at = before >= 0 ? before : over;
    if (at < 0) joined.push(part);
    else
      joined[at] = {
        ...joined[at],
        bottom: part.bottom,
        left: Math.min(joined[at].left, part.left),
        right: Math.max(joined[at].right, part.right),
      };
  }
  return [...natives, ...joined.map((area) => blockOf(rest, area))].sort(
    (a, b) => a.area.top - b.area.top || a.area.left - b.area.left,
  );
}
