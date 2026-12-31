import type { Grid } from '../../workbook/grid';
import {
  addressOf,
  areaNow,
  cellAt,
  columnName,
  MOST_COLUMNS,
  MOST_ROWS,
  relativeTo,
  rowsOf,
  type Area,
  type Shift,
} from '../../workbook/refs';
import { isError, type CellError } from '../../workbook/types';
import type { BookChange } from './changes';
import { cellListing } from './map';
import type { BookRead } from './read';

// A look at the workbook after changes, or as it would be after them. Only what they brought about
// counts: an error that was there before may be what the person asks about next.

/** Cells below each other that show an error now, from the same formula. */
export interface Broken {
  at: Area;
  /** With = the cell has the formula itself as a text: it was written into cells for texts. */
  error: CellError | '=';
  formula?: string;
  /** What the first of them refers to, for the model. */
  why: string;
}
const errorIn = (grid: Grid, row: number, column: number): Broken['error'] | undefined => {
  const value = grid.value(row, column);
  if (isError(value)) return value;
  if (typeof value === 'string' && /^=./.test(value) && !grid.formula(row, column)) return '=';
  // What it needs is gone, whatever else it does.
  return grid.isUnknown(row, column) && grid.formula(row, column)?.includes('#REF!')
    ? '#REF!'
    : undefined;
};
const errorsIn = (grid: Grid): [row: number, column: number][] => {
  const { top, left, bottom, right } = grid.area;
  const found: [number, number][] = [];
  for (let column = left; column <= right; column++)
    for (let row = top; row <= bottom; row++)
      if (errorIn(grid, row, column)) found.push([row, column]);
  return found;
};

/** The errors that weren’t there before cells came and went and others changed. */
export function brokenCells(before: BookRead, after: BookRead, shifts: Shift[]): Broken[] {
  const known = new Set<string>();
  const counts = new Map<string, number>();
  for (const [sheet, grid] of before.grids)
    for (const [row, column] of errorsIn(grid)) {
      const now = areaNow(cellAt(sheet, row, column), shifts);
      if (now) known.add(addressOf(now));
      // Rows that change places take their errors along.
      const id = `${sheet} ${column}`;
      counts.set(id, (counts.get(id) ?? 0) + 1);
    }
  const broken: Broken[] = [];
  for (const [sheet, grid] of after.grids) {
    const errors = errorsIn(grid);
    for (const [row, column] of errors) {
      if (known.has(addressOf(cellAt(sheet, row, column)))) continue;
      const own = errors.filter(([, other]) => other === column).length;
      if (own <= (counts.get(`${sheet} ${column}`) ?? 0)) continue;
      const error = errorIn(grid, row, column)!;
      const formula = grid.formula(row, column);
      const last = broken[broken.length - 1];
      const same =
        last?.at.sheet === sheet &&
        last.at.left === column &&
        last.error === error &&
        formula &&
        last.formula &&
        relativeTo(formula, row, column) === relativeTo(last.formula, last.at.top, column);
      if (same) last.at.bottom = row;
      else
        broken.push({
          ...{ at: cellAt(sheet, row, column), error },
          ...(formula && { formula }),
          why:
            error === '='
              ? `${addressOf(cellAt(sheet, row, column))} has ${JSON.stringify(grid.value(row, column)).replace(/\\"/g, '"')} as a text, not as a formula: give it the format general, and write the formula again`
              : cellListing(after, cellAt(sheet, row, column)),
        });
    }
  }
  return broken;
}
/** Errors in words for the model. */
export const tellBroken = ({ at, why }: Broken): string =>
  rowsOf(at) > 1 ? `${why} (and the same down to ${columnName(at.left)}${at.bottom})` : why;

/**
 * New formulas that give nothing in any row, or only 0 where they look something up: mostly they
 * look for the wrong cell, and IFERROR keeps quiet about it. Each with its operation.
 */
export function idleFormulas(
  changes: BookChange[],
  after: BookRead,
): { op: number; why: string }[] {
  return changes.flatMap((change) => {
    const { at, op } = change;
    if ((change.kind !== 'column' && change.kind !== 'set') || !change.formula || !at) return [];
    const grid = after.grids.get(at.sheet);
    if (!grid) return [];
    const searches = /(?:IFS?|LOOKUP|MATCH)\s*\(/i.test(change.formula);
    let first: Area | undefined;
    let count = 0;
    for (let row = at.top; row <= at.bottom; row++)
      for (let column = at.left; column <= at.right; column++) {
        const formula = grid.formula(row, column);
        // The formula of a total row is another one.
        if (!formula || /^=\s*(?:SUM|SUBTOTAL)\s*\([^(]*\)$/i.test(formula)) continue;
        const value = grid.value(row, column);
        const isNothing = value === null || value === '' || (searches && value === 0);
        if (grid.isUnknown(row, column) || !isNothing) return [];
        first ??= cellAt(at.sheet, row, column);
        count++;
      }
    return first && count > 1 ? [{ op, why: cellListing(after, first) }] : [];
  });
}

/** What the person has done to the workbook since it was read. */
export interface Drift {
  /** Lines that have come or gone. */
  shifts: Shift[];
  /** Cells with something else in them. */
  edited: Area[];
}
/** The rows or columns of a sheet, each as one text. A formula counts as one: it moves along. */
function linesOf(grid: Grid, along: 'rows' | 'columns', size: { rows: number; columns: number }) {
  const cell = (row: number, column: number) =>
    grid.formula(row, column) ? '\u0000' : grid.value(row, column);
  const [lines, across] = along === 'rows' ? [size.rows, size.columns] : [size.columns, size.rows];
  return Array.from({ length: lines }, (_, i) =>
    JSON.stringify(
      Array.from({ length: across }, (_one, j) =>
        along === 'rows' ? cell(i + 1, j + 1) : cell(j + 1, i + 1),
      ),
    ),
  );
}
/** The lines that have come or gone between two states, where nothing else has changed. */
function shiftBetween(
  before: Grid,
  now: Grid,
  along: 'rows' | 'columns',
): Shift | 'none' | undefined {
  const { sheet } = before.area;
  const down = along === 'rows';
  // Both are held against each other over the same width.
  const across = down
    ? Math.max(before.area.right, now.area.right)
    : Math.max(before.area.bottom, now.area.bottom);
  const sizeOf = ({ area }: Grid) =>
    down ? { rows: area.bottom, columns: across } : { rows: across, columns: area.right };
  // Excel may count empty lines after the last one, too.
  const filled = (lines: string[]) => {
    while (lines.length && /^\[(?:null,?)*\]$/.test(lines[lines.length - 1])) lines.pop();
    return lines;
  };
  const [old, own] = [before, now].map((grid) => filled(linesOf(grid, along, sizeOf(grid))));
  let first = 0;
  while (first < old.length && first < own.length && old[first] === own[first]) first++;
  let last = 0;
  const most = Math.min(old.length, own.length) - first;
  while (last < most && old[old.length - 1 - last] === own[own.length - 1 - last]) last++;
  const [gone, come] = [old.length - first - last, own.length - first - last];
  if (!gone && !come) return 'none';
  if (gone && come) return undefined;
  const [from, to] = [first + 1, first + (gone || come)];
  const area = down
    ? { sheet, top: from, bottom: to, left: 1, right: MOST_COLUMNS }
    : { sheet, top: 1, bottom: MOST_ROWS, left: from, right: to };
  return { area, added: !gone, along };
}
/**
 * What has happened to a workbook between two looks at it. Nothing is returned when that can’t be
 * told: then nobody knows any more which cells an address means.
 */
export function drift(before: BookRead, now: BookRead): Drift | undefined {
  const found: Drift = { shifts: [], edited: [] };
  for (const [sheet, grid] of before.grids) {
    const other = now.grids.get(sheet);
    if (!other || other === grid) continue;
    // Of a long sheet both may only have been read in part.
    if (before.partly.has(sheet) !== now.partly.has(sheet)) continue;
    const rows = shiftBetween(grid, other, 'rows');
    if (rows === 'none') continue;
    const columns = rows ? undefined : shiftBetween(grid, other, 'columns');
    const shift = rows ?? (columns === 'none' ? undefined : columns);
    if (shift) {
      found.shifts.push(shift);
      continue;
    }
    const { bottom, right } = grid.area;
    const last = {
      bottom: Math.max(bottom, other.area.bottom),
      right: Math.max(right, other.area.right),
    };
    const edited: Area[] = [];
    let cells = 0;
    for (let row = 1; row <= last.bottom; row++)
      for (let column = 1; column <= last.right; column++) {
        cells += grid.isEmpty(row, column) ? 0 : 1;
        const same =
          grid.formula(row, column) || other.formula(row, column)
            ? grid.formula(row, column) === other.formula(row, column)
            : grid.value(row, column) === other.value(row, column);
        if (!same) edited.push(cellAt(sheet, row, column));
      }
    // A few cells were written into. More than that is another sheet by now.
    if (edited.length > Math.max(6, cells / 4)) return undefined;
    found.edited.push(...edited);
  }
  return found;
}
