import {
  columnNamed,
  grouped,
  inOrder,
  readCondition,
  readOrder,
  rowsBy,
  rowsWhere,
} from '../../workbook/query';
import {
  addressOf,
  columnName,
  contains,
  overlaps,
  parseArea,
  rowsOf,
  type Area,
} from '../../workbook/refs';
import { Grid } from '../../workbook/grid';
import { dateIn, isDateFormat, numberIn } from '../../workbook/numbers';
import { blocksOn } from '../../workbook/profile';
import type { Cell } from '../../workbook/types';
import { areaIn, blockIn, fieldsOf, type Desk, type Fields } from './changes';
import { rangeListing, shownValue } from './map';
import type { BlockInfo } from '../../workbook/profile';
import { sheetNamed, type BookRead } from './read';

// What the model asks to see before it goes on: cells, or figures worked out from all rows.

/** Groups of a calculation, rows of a table, and requests at once, that are answered. */
const MOST_LINES = 200;
const MOST_ROWS = 60;
const MOST_LOOKS = 12;

/** The workbook with nothing in it but some cells: what a person lets the model see. */
export function onlySeen(read: BookRead, only: Area[]): BookRead {
  const sheets = [...new Set(only.map(({ sheet }) => sheet))];
  const grids = new Map<string, Grid>();
  const parts = new Map<string, Area[]>();
  for (const sheet of sheets) {
    const grid = read.grids.get(sheet);
    if (!grid) continue;
    const areas = only.filter((area) => area.sheet === sheet && overlaps(area, grid.area));
    const seen = (row: number, column: number) =>
      areas.some(
        ({ top, left, bottom, right }) =>
          row >= top && row <= bottom && column >= left && column <= right,
      );
    parts.set(sheet, areas);
    grids.set(sheet, grid.part(seen));
  }
  const info = {
    ...read.info,
    names: undefined,
    sheets: read.info.sheets
      .filter(({ name }) => grids.has(name))
      .map((sheet) => ({
        ...{ name: sheet.name, used: sheet.used, locked: sheet.locked, filter: sheet.filter },
        tables: sheet.tables.filter(({ range }) =>
          parts.get(sheet.name)!.some((area) => contains(area, parseArea(range, sheet.name)!)),
        ),
        charts: [],
      })),
  };
  return {
    ...{ info, grids, partly: new Map(), unread: [] },
    blocks: new Map(
      info.sheets.map((sheet) => [sheet.name, blocksOn(grids.get(sheet.name)!, sheet)]),
    ),
  };
}

/** A group or a figure. A period such as 2026-03 needs no quotes. */
const shownIn = (value: Cell) =>
  typeof value === 'string' && /^\d{4}[-\dQ]*$/.test(value)
    ? value
    : shownValue(value, 'General') || '(empty)';
/** As many lines as are asked for, and how many there are besides. */
function firstOf(lines: string[], own: Fields, most: number): string[] {
  const top = [own.show].flat().map((one) => /^\s*top\s*(\d+)\s*$/i.exec(String(one))?.[1]);
  const asked = Number(own.first ?? own.top ?? own.limit ?? top.find(Boolean));
  const count = Math.min(asked >= 1 ? Math.floor(asked) : most, MOST_LINES);
  const more = lines.length - count;
  return [...lines.slice(0, count), ...(more > 0 ? [`… and ${more} more`] : [])];
}
/**
 * A table whose dates and numbers count as such where they stand as texts, and what those are. In
 * Excel they would be left out of a sum or a month, and the answer would be wrong.
 */
function asSaid(grid: Grid, { columns }: BlockInfo): { grid: Grid; told: string[] } {
  const said = (rows: number[], column: number, read: (text: string) => number | undefined) =>
    rows.flatMap((row) => {
      const value = read(String(grid.value(row, column)));
      return value === undefined ? [] : [{ row, column, value }];
    });
  const dates = columns.flatMap(({ column, datesAsText, formats }) => {
    const code = formats.find(([own]) => isDateFormat(own))?.[0] ?? 'yyyy-mm-dd';
    return said(datesAsText, column, (text) => {
      const date = dateIn(text);
      return date && 'value' in date ? date.value : undefined;
    }).map((one) => ({ ...one, code }));
  });
  const numbers = columns.flatMap(({ column, numbersAsText }) =>
    said(numbersAsText, column, (text) => numberIn(text)?.value),
  );
  const tell = (some: { row: number; column: number }[], are: string, is: string) =>
    some.length
      ? [
          `${some.length} text${some.length > 1 ? `s that are ${are}` : ` that is ${is}`}, such as ${columnName(some[0].column)}${some[0].row} “${String(grid.value(some[0].row, some[0].column))}”`,
        ]
      : [];
  const all = [...tell(dates, 'dates', 'a date'), ...tell(numbers, 'numbers', 'a number')];
  return {
    grid: all.length ? grid.with([...dates, ...numbers]) : grid,
    told: all.length ? [`Counted as what they say: ${all.join('; ')}`] : [],
  };
}
/** The rows of a table that meet a condition, in the order that is asked for. */
function rowsAsked(grid: Grid, block: BlockInfo, own: Fields): string[] {
  const rows = rowsBy(grid, block, { where: own.where, sort: own.sort ?? own.order });
  if (!rows.length) return ['no such rows'];
  const named = [own.columns ?? []].flat().map((one) => columnNamed(block, one));
  const some = block.columns.filter(({ column }) => named.includes(column));
  const columns = some.length ? some : block.columns;
  const heads = columns.map(({ name, column }) => name || columnName(column));
  const lines = rows.map((row) =>
    [
      row,
      ...columns.map(({ column }) => shownValue(grid.value(row, column), grid.format(row, column))),
    ].join(' | '),
  );
  return [['Row', ...heads].join(' | '), ...firstOf(lines, own, MOST_ROWS)];
}
/**
 * Groups or figures of a table. The largest comes first, unless another order is asked for, and
 * the line above says so.
 */
function groupsAsked(
  grid: Grid,
  block: BlockInfo,
  own: Fields,
): { order: string; lines: string[] } {
  const { headers, rows, left, largestFirst } = grouped(grid, block, own, true);
  let sorted = rows;
  for (const one of [own.sort ?? own.order ?? []].flat().reverse()) {
    const { name, down } = readOrder(one, (words) => headers.includes(words));
    const at = headers.findIndex((head) => head === name || head.endsWith(` ${name}`));
    if (at >= 0) sorted = inOrder(sorted, (row) => row[at], down);
  }
  const lines = sorted.map((row) => row.map(shownIn).join(' | '));
  // With what they are together: a model adds them up in its head, and goes wrong.
  const { length: keys } = [own.by ?? []].flat();
  const isAsked = (own.sort ?? own.order) !== undefined;
  const [whole] =
    keys && rows.length > 1 ? grouped(grid, block, { ...own, by: undefined }).rows : [];
  const all = whole && ['All together', ...Array<string>(keys - 1).fill(''), ...whole.map(shownIn)];
  return {
    order: largestFirst && !isAsked ? `, the largest ${headers[keys]} first` : '',
    lines: [
      headers.join(' | '),
      ...firstOf(lines, own, MOST_LINES),
      ...(all ? [all.join(' | ')] : []),
      ...(left ? [left] : []),
    ],
  };
}
/** What the model asks to see: the same of several tables is asked for of each. */
export const eachOf = (wanted: unknown[]): unknown[] =>
  wanted.flatMap((one) => {
    const { from } = fieldsOf(one);
    return Array.isArray(from)
      ? from.map((name) => ({ ...fieldsOf(one), from: name as unknown }))
      : [one];
  });
/** Tells what is asked for from anything else, whatever order it is said in. */
export const askedFor = (one: unknown): string =>
  typeof one === 'string'
    ? one
    : JSON.stringify(Object.entries(fieldsOf(one)).sort(([a], [b]) => (a < b ? -1 : 1)));
/** Answers what the model asks to see, one after the other. */
export function lookUp(read: BookRead, wanted: unknown[]): string {
  const desk: Desk = { read, shifts: [], currency: '', keep: [] };
  const all = eachOf(wanted);
  const answers = all.slice(0, MOST_LOOKS).map((one): string => {
    const own = fieldsOf(one);
    const about = typeof one === 'string' ? one : JSON.stringify(one);
    try {
      const range = typeof one === 'string' ? one : own.range;
      if (
        own.from === undefined &&
        own.show === undefined &&
        own.by === undefined &&
        own.where === undefined
      )
        return rangeListing(read, areaIn(desk, range, 'read'));
      const block = blockIn(desk, own.from ?? own.range ?? own.table);
      const { grid, told } = asSaid(read.grids.get(block.area.sheet)!, block);
      // With the names of columns rows are meant, whatever else it says.
      const isRows = own.columns !== undefined || (own.show === undefined && own.by === undefined);
      if (isRows && !own.where && !own.sort && !own.order && !own.columns)
        return rangeListing(read, block.area);
      const count = rowsWhere(grid, block, readCondition(own.where, block)).length;
      const { order, lines } = isRows
        ? { order: '', lines: rowsAsked(grid, block, own) }
        : groupsAsked(grid, block, own);
      return [
        `${about}, from ${addressOf(block.area)}, ${count} of ${rowsOf(block.body)} rows${order}`,
        ...lines,
        ...told,
      ].join('\n');
    } catch (error) {
      return `${about}: ${(error as Error).message}`;
    }
  });
  if (all.length > MOST_LOOKS) answers.push(`Only ${MOST_LOOKS} are answered at once.`);
  return answers.join('\n\n');
}

/** The sheets that operations or what is asked for are about: all of their rows are needed. */
export function sheetsNeeded(given: unknown, { info }: BookRead): string[] {
  const names = new Set<string>();
  const add = (text: string) => {
    for (const [, sheet] of text.matchAll(/('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/gu)) {
      const own = sheetNamed(info, sheet.replace(/^'|'$/g, '').replace(/''/g, "'"));
      if (own) names.add(own.name);
    }
    const whole = sheetNamed(info, text);
    if (whole) names.add(whole.name);
  };
  const walk = (value: unknown) => {
    if (typeof value === 'string') add(value);
    else if (typeof value === 'object' && value !== null) Object.values(value).forEach(walk);
  };
  for (const one of [given ?? []].flat()) {
    const { size } = names;
    walk(one);
    // What names no sheet is about the active one.
    if (names.size === size) names.add(info.active);
  }
  return [...names];
}
