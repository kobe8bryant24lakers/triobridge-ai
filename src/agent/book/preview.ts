import { shownAs } from '../../workbook/numbers';
import {
  addressOf,
  areaNow,
  cellAt,
  columnsOf,
  rowsOf,
  type Area,
  type Shift,
} from '../../workbook/refs';
import type { Cell } from '../../workbook/types';
import type { BookChange } from './changes';
import type { BookRead } from './read';

/** The first of the cells that a change is about, as Excel shows them. */
export interface Preview {
  /** What was in them, and what is or will be. Of new cells there is nothing before. */
  cells?: {
    at: string;
    was?: string;
    now: string;
    /** It was a text that looks like the number it is now. */
    text?: true;
  }[];
  /** The first rows of something new, as wide as fits. */
  rows?: string[][];
  /** How many cells or rows there are in all. */
  count: number;
}
const MOST_CELLS = 6;
const MOST_ROWS = 7;
const MOST_COLUMNS = 6;

/** A cell as it is shown. Of a formula that can’t be worked out here the formula is. */
function shownIn(read: BookRead, { sheet, top, left }: Area): string {
  const grid = read.grids.get(sheet);
  if (!grid) return '';
  if (grid.isUnknown(top, left)) return grid.formula(top, left) ?? '';
  return shown(grid.value(top, left), grid.format(top, left));
}
function shown(value: Cell, code: string): string {
  if (value === null) return '';
  if (typeof value === 'number') return shownAs(value, code) ?? String(value);
  return typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value;
}

interface Probe {
  at: Area;
  was?: string;
  isText?: boolean;
}
/** The cells to show of a change, with what is in them before it. */
export function probesOf(change: BookChange, read: BookRead): { cells: Probe[]; count: number } {
  const probe = (at: Area): Probe => ({
    ...{ at, was: shownIn(read, at) },
    isText: typeof read.grids.get(at.sheet)?.value(at.top, at.left) === 'string',
  });
  switch (change.kind) {
    case 'set': {
      const { area, entries } = change;
      const all = entries.flatMap((row, r) =>
        row.flatMap((entry, c) =>
          entry === null ? [] : [cellAt(area.sheet, area.top + r, area.left + c)],
        ),
      );
      return {
        cells: all.slice(0, MOST_CELLS).map(probe),
        count: all.length,
      };
    }
    case 'clean':
    case 'replace':
    case 'compute':
      return {
        cells: change.cells.slice(0, MOST_CELLS).map(({ at }) => probe(at)),
        count: change.cells.length,
      };
    case 'column': {
      const { sheet, top, bottom, left } = change.area;
      const rows = Array.from({ length: bottom - top + 1 }, (_, i) => top + i);
      return {
        cells: rows.slice(0, MOST_CELLS).map((row) => ({ at: cellAt(sheet, row, left) })),
        count: rows.length - 1,
      };
    }
    default:
      return { cells: [], count: 0 };
  }
}
/** What is to be seen of a change once all are made. `shifts` have come after it. */
export function previewOf(
  change: BookChange,
  { cells, count }: ReturnType<typeof probesOf>,
  after: BookRead,
  shifts: Shift[],
): Preview | undefined {
  if (['rows', 'total', 'summary', 'sheet'].includes(change.kind) && 'area' in change) {
    const at = areaNow(change.area, shifts);
    if (!at) return undefined;
    return {
      rows: Array.from({ length: Math.min(rowsOf(at), MOST_ROWS) }, (_, r) =>
        Array.from({ length: Math.min(columnsOf(at), MOST_COLUMNS) }, (_one, c) =>
          shownIn(after, cellAt(at.sheet, at.top + r, at.left + c)),
        ),
      ),
      count: rowsOf(at),
    };
  }
  const found = cells.flatMap(({ at, was, isText }) => {
    const place = areaNow(at, shifts);
    if (!place) return [];
    const now = shownIn(after, place);
    const isNumber = typeof after.grids.get(place.sheet)?.value(place.top, place.left) === 'number';
    return [
      {
        ...{ at: addressOf(place, false), now },
        ...(was !== undefined && { was }),
        ...(isText && isNumber && was?.trim() === now && { text: true as const }),
      },
    ];
  });
  return found.length ? { cells: found, count } : undefined;
}
