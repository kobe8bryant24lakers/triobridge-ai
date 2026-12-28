import { grouped, rowsWhere, readCondition } from '../../workbook/query';
import { addressOf, contains, overlaps, parseArea, rowsOf, type Area } from '../../workbook/refs';
import { Grid } from '../../workbook/grid';
import { blocksOn } from '../../workbook/profile';
import type { Cell } from '../../workbook/types';
import { areaIn, blockIn, fieldsOf, type Desk } from './changes';
import { rangeListing, shownValue } from './map';
import { sheetNamed, type BookRead } from './read';

// What the model asks to see before it goes on: cells, or figures worked out from all rows.

/** Rows of a calculation, and requests at once, that are answered. */
const MOST_LINES = 200;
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
const told = (value: Cell) =>
  typeof value === 'string' && /^\d{4}[-\dQ]*$/.test(value)
    ? value
    : shownValue(value, 'General') || '(empty)';
/** Answers what the model asks to see, one after the other. */
export function lookUp(read: BookRead, wanted: unknown[]): string {
  const desk: Desk = { read, shifts: [], currency: '', keep: [] };
  const answers = wanted.slice(0, MOST_LOOKS).map((one): string => {
    const own = fieldsOf(one);
    const about = typeof one === 'string' ? one : JSON.stringify(one);
    try {
      const range = typeof one === 'string' ? one : own.range;
      if (own.from === undefined && own.show === undefined && own.by === undefined)
        return rangeListing(read, areaIn(desk, range, 'read'));
      const block = blockIn(desk, own.from ?? own.range ?? own.table);
      const grid = read.grids.get(block.area.sheet)!;
      const { headers, rows } = grouped(grid, block, own);
      const count = rowsWhere(grid, block, readCondition(own.where, block)).length;
      return [
        `${about}, from ${addressOf(block.area)}, ${count} of ${rowsOf(block.body)} rows`,
        headers.join(' | '),
        ...rows.slice(0, MOST_LINES).map((row) => row.map(told).join(' | ')),
        ...(rows.length > MOST_LINES ? [`… and ${rows.length - MOST_LINES} more`] : []),
      ].join('\n');
    } catch (error) {
      return `${about}: ${(error as Error).message}`;
    }
  });
  if (wanted.length > MOST_LOOKS) answers.push(`Only ${MOST_LOOKS} are answered at once.`);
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
