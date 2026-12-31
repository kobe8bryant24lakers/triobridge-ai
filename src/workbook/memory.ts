// A workbook in memory that behaves like Excel: for the browser demo and the tests, and to try
// changes out before they are made.
import { blocksOf } from './blocks';
import { evaluate, type Place } from './calc';
import type { Grid } from './grid';
import { dateIn, numberIn } from './numbers';
import {
  addressOf,
  adjusted,
  areaAfter,
  areaNow,
  cellAt,
  columnsOf,
  contains,
  mapped,
  MOST_COLUMNS,
  overlaps,
  parseArea,
  referencesIn,
  rowsOf,
  shifted,
  withSheets,
  type Area,
  type Shift,
} from './refs';
import { shiftOf } from './steps';
import {
  isError,
  type BookInfo,
  type Cell,
  type ChartSpec,
  type Entry,
  type Filtered,
  type Look,
  type LookKey,
  type Reply,
  type Rule,
  type SheetInfo,
  type Step,
  type WorkbookAccess,
} from './types';

/** What is left of an area without some of its cells. */
function without(area: Area, cut: Area): Area[] {
  if (!overlaps(area, cut)) return [area];
  const top = Math.max(area.top, cut.top);
  const bottom = Math.min(area.bottom, cut.bottom);
  const all = [
    { ...area, bottom: cut.top - 1 },
    { ...area, top: cut.bottom + 1 },
    { ...area, top, bottom, right: cut.left - 1 },
    { ...area, top, bottom, left: cut.right + 1 },
  ];
  return all.filter((one) => one.top <= one.bottom && one.left <= one.right);
}

interface Stored {
  /** What is in it, or what its formula gives: undefined when that can’t be told here. */
  value: Cell | undefined;
  formula?: string;
  look: Look;
  /** Its formula has to be worked out again. */
  stale?: boolean;
  /** The cells its formula refers to. */
  needs?: Area[];
  /** A heading that Excel has given, since there was none. */
  named?: boolean;
}
interface Sheet {
  name: string;
  cells: Map<number, Stored>;
  widths: Map<number, number>;
  tables: { name: string; area: Area; style?: string; totals?: boolean }[];
  charts: ({ name: string } & Partial<ChartSpec>)[];
  rules: { id: string; range: string; rule: Rule }[];
  options: { range: string; list: string[] }[];
  hidden?: boolean;
  locked?: boolean;
  pivots?: string[];
  frozen?: { rows: number; columns: number };
  filter?: { range: string; hides: boolean; by?: Filtered[] };
  /** The last row that was read, and the last one there is; what is between isn’t known. */
  known: number;
  rows?: number;
  /** Goes up with each change of what is on it. */
  version: number;
  extent?: Extent;
}
interface Extent {
  rows: number;
  columns: number;
  top: number;
  left: number;
}
export interface MemorySheet {
  name: string;
  cells: Entry[][];
  hidden?: boolean;
  locked?: boolean;
  /** Number formats by range. */
  formats?: Record<string, string>;
}
/** The workbook, and what tests and the demo look at and do beside the connection. */
export interface MemoryWorkbook extends WorkbookAccess {
  /** What was done, a line each: “write Sales!A1:B2”. Reading isn't listed. */
  log: string[];
  sheets: Sheet[];
  active: string;
  selected: string[];
  /** The person writes into a cell. */
  type(address: string, entry: Entry): void;
  /** What is in the workbook now, and how often the contents of a sheet have changed. */
  info(): BookInfo;
  versionOf(sheet: string): number;
  /** Steps carried out at once. They throw what they can’t do. */
  carryOut(steps: Step[]): Reply[];
  /** Makes a step fail with what this returns. */
  refuse?: (step: Step) => string | undefined;
  onChange?: () => void;
}

const PLAIN: Required<Omit<Look, 'lines'>> & Pick<Look, 'lines'> = {
  ...{ number: 'General', bold: false, italic: false, underline: false, color: '#000000' },
  ...{ fill: 'none', size: 11, font: 'Aptos Narrow', align: 'general', wrap: false, lines: {} },
};
/** Cells by one number each: a sheet can have many of them. */
const WIDE = MOST_COLUMNS + 1;
const key = (row: number, column: number) => row * WIDE + column;
const placeOf = (at: number): [row: number, column: number] => [Math.floor(at / WIDE), at % WIDE];
/** So long, in milliseconds, formulas are worked out in one go when a change is only tried out. */
const MOST_TIME = 1500;

/** What Excel makes of something typed into a cell with this format. */
function typed(entry: string, look: Look): Pick<Stored, 'value' | 'formula'> & { number?: string } {
  if (entry.startsWith("'")) return { value: entry.slice(1) };
  if (look.number === '@') return { value: entry };
  if (/^=./.test(entry)) return { value: undefined, formula: entry };
  if (/^(?:true|false)$/i.test(entry)) return { value: /^t/i.test(entry) };
  if (isError(entry.toUpperCase())) return { value: entry.toUpperCase() };
  const plain = entry.trim();
  if (plain && !Number.isNaN(Number(plain))) return { value: Number(plain) };
  const general = !look.number || look.number === 'General';
  const number = numberIn(entry);
  if (number) return { value: number.value, ...(general && number.percent && { number: '0%' }) };
  const date = dateIn(entry);
  if (date)
    return {
      value: 'value' in date ? date.value : date.monthFirst,
      ...(general && { number: 'yyyy-mm-dd' }),
    };
  return { value: entry };
}

/** What of an object is there. */
const given = <T extends object>(all: T): Partial<T> =>
  Object.fromEntries(Object.entries(all).filter(([, one]) => one !== undefined)) as Partial<T>;

const empty = (name: string): Sheet => ({
  ...{ name, cells: new Map(), widths: new Map(), known: Infinity, version: 0 },
  ...{ tables: [], charts: [], rules: [], options: [] },
});

/** Formulas that say nothing of the cells they need: those of tables, names, and a few functions. */
const isLoose = (formula: string, names: RegExp | undefined) =>
  /\[|\b(?:INDIRECT|OFFSET)\s*\(/i.test(formula) || Boolean(names?.test(formula));

function bookOf(sheets: Sheet[], base: BookInfo, draft: boolean): MemoryWorkbook {
  let last = 0;
  /** Cells that got other contents, and whether anything has to be worked out again. */
  let changed: Area[] = [];
  let unsettled = !draft;
  const under = new Set<Stored>();
  const ranges = new Map<string, Cell[][]>();
  const names = base.names?.length
    ? new RegExp(
        `(?:^|[^\\p{L}\\p{N}_.])(?:${base.names.map(({ name }) => name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')})(?![\\p{L}\\p{N}_.(])`,
        'iu',
      )
    : undefined;

  const sheetNamed = (name: string) =>
    book.sheets.find((sheet) => sheet.name === name) ??
    book.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
  const sheetOf = (name: string): Sheet => {
    const found = sheetNamed(name);
    if (!found) throw new Error(`There is no sheet ${name}.`);
    return found;
  };
  const areaIn = (sheet: string, range: string): Area => {
    const area = parseArea(range, sheet);
    if (!area) throw new Error(`${range} is no range.`);
    return area;
  };
  function extentOf(sheet: Sheet): Extent {
    if (sheet.extent) return sheet.extent;
    const found = { rows: sheet.rows ?? 0, columns: 0, top: Infinity, left: Infinity };
    for (const [at, { value, formula }] of sheet.cells) {
      if (value === null && !formula) continue;
      const [row, column] = placeOf(at);
      found.rows = Math.max(found.rows, row);
      found.columns = Math.max(found.columns, column);
      found.top = Math.min(found.top, row);
      found.left = Math.min(found.left, column);
    }
    return (sheet.extent = found);
  }
  const touch = (sheet: Sheet) => {
    ranges.clear();
    sheet.version++;
    sheet.extent = undefined;
  };
  /** The cells that a formula needs, on sheets as they are called. */
  const needsOf = (cell: Stored, sheet: string): Area[] =>
    (cell.needs ??= referencesIn(cell.formula!, sheet).map((area) => ({
      ...area,
      sheet: sheetNamed(area.sheet)?.name ?? area.sheet,
    })));

  /** All cells with a formula, those above before those below. */
  const formulasOf = (sheet: Sheet) =>
    [...sheet.cells]
      .filter(([, { formula }]) => formula)
      .sort(([one], [other]) => one - other)
      .map(([at, cell]) => ({ sheet, at, cell }));
  /** Finds the formulas whose cells have changed, and those that need these. */
  function settle() {
    if (!unsettled) return;
    unsettled = false;
    const all = book.sheets.flatMap(formulasOf);
    // The formulas of each column, from top to bottom.
    const byColumn = new Map<string, { row: number; cell: Stored }[]>();
    for (const { sheet, at, cell } of all) {
      const [row, column] = placeOf(at);
      const id = `${column} ${sheet.name}`;
      const own = byColumn.get(id);
      if (own) own.push({ row, cell });
      else byColumn.set(id, [{ row, cell }]);
    }
    const areas = changed;
    const cells = new Map<Stored, boolean>();
    const seen = new Map<string, boolean>();
    const hasStale = (sheet: string, column: number, top: number, bottom: number) => {
      const own = byColumn.get(`${column} ${sheet}`) ?? [];
      let [from, to] = [0, own.length];
      while (from < to) {
        const middle = (from + to) >> 1;
        if (own[middle].row < top) from = middle + 1;
        else to = middle;
      }
      for (; from < own.length && own[from].row <= bottom; from++)
        if (cellIsStale(own[from].cell, sheet)) return true;
      return false;
    };
    const rangeIsStale = (area: Area): boolean => {
      const { sheet, top, left, bottom, right } = area;
      const id = addressOf(area);
      const before = seen.get(id);
      if (before !== undefined) return before;
      let stale = areas.some((one) => overlaps(one, area));
      const own = sheetNamed(sheet);
      const last = own ? Math.min(right, extentOf(own).columns) : 0;
      for (let column = left; !stale && column <= last; column++)
        stale = hasStale(sheet, column, top, bottom);
      seen.set(id, stale);
      return stale;
    };
    const cellIsStale = (cell: Stored, sheet: string): boolean => {
      if (cell.stale) return true;
      const before = cells.get(cell);
      if (before !== undefined) return before;
      cells.set(cell, false);
      const stale =
        needsOf(cell, sheet).some(rangeIsStale) ||
        (areas.length > 0 && isLoose(cell.formula!, names));
      cells.set(cell, stale);
      return stale;
    };
    for (const { sheet, cell } of all) {
      let stale = true;
      try {
        stale = cellIsStale(cell, sheet.name);
      } catch (error) {
        // A chain of cells too long to follow.
        if (!(error instanceof RangeError)) throw error;
      }
      if (!stale || cell.stale) continue;
      cell.stale = true;
      touch(sheet);
    }
    changed = [];
    // From top to bottom, so that a running total has the one above it already.
    const until = draft ? Date.now() + MOST_TIME : Infinity;
    for (const { sheet, at, cell } of all) {
      if (!cell.stale) continue;
      const [row, column] = placeOf(at);
      try {
        if (Date.now() > until) throw new RangeError('It takes too long.');
        valueAt({ sheet: sheet.name, row, column });
      } catch (error) {
        if (!(error instanceof RangeError)) throw error;
        under.clear();
        cell.value = undefined;
        cell.stale = false;
      }
    }
  }
  function valueAt({ sheet, row, column }: Place): Cell | undefined {
    const own = sheetOf(sheet);
    const cell = own.cells.get(key(row, column));
    if (!cell) return row > own.known ? undefined : null;
    if (!cell.formula || !cell.stale) return cell.value;
    // A formula that needs itself.
    if (under.has(cell)) return 0;
    under.add(cell);
    cell.value = evaluate(
      cell.formula,
      { sheet, row, column },
      {
        cell: (name, r, c) => valueAt({ sheet: name, row: r, column: c }),
        extent: (name) => {
          const other = sheetNamed(name);
          return other && extentOf(other);
        },
        ranges,
      },
    );
    under.delete(cell);
    cell.stale = false;
    return cell.value;
  }
  /** What a cell shows: Excel has something for a formula that isn't known here. */
  const shownAt = (sheet: Sheet, row: number, column: number): Cell => {
    const value = valueAt({ sheet: sheet.name, row, column });
    return value === undefined ? (draft ? null : '#NAME?') : value;
  };

  const cellOf = (sheet: Sheet, row: number, column: number): Stored => {
    const at = key(row, column);
    const found = sheet.cells.get(at) ?? { value: null, look: {} };
    sheet.cells.set(at, found);
    return found;
  };
  const setFormula = (cell: Stored, formula: string | undefined) => {
    cell.formula = formula;
    cell.needs = undefined;
    cell.stale = formula !== undefined;
  };
  function enter(sheet: Sheet, row: number, column: number, entry: Entry) {
    if (entry === null) return;
    const cell = cellOf(sheet, row, column);
    cell.named = undefined;
    if (typeof entry !== 'string' || entry === '') {
      cell.value = entry === '' ? null : cell.look.number === '@' ? String(entry) : entry;
      setFormula(cell, undefined);
      return;
    }
    const { value, formula, number } = typed(entry, cell.look);
    cell.value = value;
    // Excel writes a sheet's name as the sheet has it.
    setFormula(cell, formula && withSheets(formula, (name) => sheetNamed(name)?.name ?? name));
    if (number) cell.look = { ...cell.look, number };
  }
  /** The headings of a table are texts, and Excel names those that say nothing. */
  function nameColumns(sheet: Sheet, { top, left, right }: Area) {
    const columns = Array.from({ length: right - left + 1 }, (_, i) => left + i);
    const names = columns.map((column) => shownAt(sheet, top, column));
    const taken = new Set(names.map((name) => String(name).toLowerCase()));
    let count = 0;
    columns.forEach((column, i) => {
      const cell = cellOf(sheet, top, column);
      const given = names[i] === null;
      do count += given ? 1 : 0;
      while (given && taken.has(`column${count}`));
      if (given) cell.named = true;
      cell.value = given ? `Column${count}` : String(names[i]);
      setFormula(cell, undefined);
    });
    altered({ sheet: sheet.name, top, bottom: top, left, right });
  }
  /**
   * Gives a table another size. Formulas anywhere that take all of its rows take all of them
   * afterwards, and the names that Excel gave go with their columns.
   */
  function resize(sheet: Sheet, table: Sheet['tables'][number], area: Area) {
    settle();
    const old = table.area;
    const total = table.totals ? 1 : 0;
    const takesAll = (own: Area) =>
      own.sheet === sheet.name &&
      own.bottom === old.bottom - total &&
      (own.top === old.top || (own.top === old.top + 1 && own.bottom > old.top)) &&
      own.left >= old.left &&
      own.right <= old.right;
    if (area.bottom !== old.bottom)
      for (const one of book.sheets)
        for (const cell of one.cells.values()) {
          if (!cell.formula) continue;
          const next = mapped(cell.formula, one.name, (own) =>
            takesAll(own) ? { ...own, bottom: area.bottom - total } : own,
          );
          if (next === cell.formula) continue;
          setFormula(cell, next);
          cell.stale = true;
          touch(one);
          unsettled = true;
        }
    for (let column = old.left; column <= old.right; column++) {
      const cell = sheet.cells.get(key(old.top, column));
      if (cell?.named && (column < area.left || column > area.right)) {
        cell.value = null;
        cell.named = undefined;
      }
    }
    table.area = area;
    nameColumns(sheet, area);
  }
  /** Cells got other contents, all at once. */
  function altered(area: Area) {
    touch(sheetOf(area.sheet));
    changed.push(area);
    unsettled = true;
  }
  const lookAt = (sheet: Sheet, row: number, column: number, keys: LookKey[]): Look => {
    const own = sheet.cells.get(key(row, column))?.look ?? {};
    return Object.fromEntries(keys.map((one) => [one, own[one] ?? PLAIN[one]]));
  };
  function blocks<T>(
    area: Area,
    valueOf: (row: number, column: number) => T,
    same: (one: T, other: T) => boolean = Object.is,
  ) {
    const { top, left, sheet } = area;
    return blocksOf(
      rowsOf(area),
      columnsOf(area),
      (row, column) => valueOf(top + row, left + column),
      same,
    ).map((one) => ({
      range: addressOf(
        {
          ...{ sheet, top: top + one.top, left: left + one.left },
          ...{ bottom: top + one.bottom, right: left + one.right },
        },
        false,
      ),
      value: one.value,
    }));
  }

  /** Cells of a sheet come or go in several places, one after the other, and the rest follows. */
  function shift(shifts: Shift[]) {
    settle();
    const [{ area, along }] = shifts;
    const sheet = sheetOf(area.sheet);
    const down = along === 'rows';
    // Formulas that lose cells, get some between theirs, or see others from now on.
    const isAltered = (need: Area, { area: own, added }: Shift) => {
      const beside = down
        ? need.right < own.left || need.left > own.right
        : need.bottom < own.top || need.top > own.bottom;
      const [first, last] = down ? [need.top, need.bottom] : [need.left, need.right];
      const [from, to] = down ? [own.top, own.bottom] : [own.left, own.right];
      if (beside || last < from) return false;
      const partly = down
        ? need.left < own.left || need.right > own.right
        : need.top < own.top || need.bottom > own.bottom;
      return partly || (added ? first < from : first <= to);
    };
    const altersNeeds = (need: Area) => {
      if (need.sheet !== sheet.name) return false;
      let now: Area | undefined = need;
      for (const one of shifts) {
        if (!now || isAltered(now, one)) return true;
        now = areaAfter(now, one);
      }
      return !now;
    };
    for (const one of book.sheets)
      for (const cell of one.cells.values()) {
        if (!cell.formula) continue;
        const alters = needsOf(cell, one.name).some(altersNeeds);
        const next = adjusted(cell.formula, one.name, ...shifts);
        if (next === cell.formula && !alters) continue;
        const { stale } = cell;
        setFormula(cell, next);
        cell.stale = alters || stale;
        if (alters) touch(one);
      }
    const moved = (own: Area) => areaNow(own, shifts);
    const cells = new Map<number, Stored>();
    const lines = new Map<number, number | undefined>();
    for (const [at, cell] of sheet.cells) {
      const [row, column] = placeOf(at);
      const inside = down
        ? column >= area.left && column <= area.right
        : row >= area.top && row <= area.bottom;
      if (!inside) {
        cells.set(at, cell);
        continue;
      }
      const line = down ? row : column;
      if (!lines.has(line)) {
        const now = moved(
          down
            ? { ...area, top: line, bottom: line, left: area.left, right: area.left }
            : { ...area, left: line, right: line, top: area.top, bottom: area.top },
        );
        lines.set(line, now && (down ? now.top : now.left));
      }
      const next = lines.get(line);
      if (next) cells.set(down ? key(next, column) : key(row, next), cell);
    }
    sheet.cells = cells;
    for (const { area: own, added } of shifts) {
      const [from, to] = down ? [own.top, own.bottom] : [own.left, own.right];
      const by = (to - from + 1) * (added ? 1 : -1);
      if (down && sheet.rows) sheet.rows += by;
      if (down && sheet.rows && from <= sheet.known) sheet.known += by;
      if (!added || from < 2) continue;
      // New cells look like those before them.
      for (const [at, { look }] of [...cells]) {
        const [row, column] = placeOf(at);
        const before = down
          ? row === from - 1 && column >= own.left && column <= own.right
          : column === from - 1 && row >= own.top && row <= own.bottom;
        for (let line = from; before && line <= to; line++)
          cells.set(down ? key(line, column) : key(row, line), { value: null, look });
      }
    }
    const rangeNow = (range: string) => {
      const now = moved(areaIn(sheet.name, range));
      return now && addressOf(now, false);
    };
    const follow = <T extends { range: string }>(all: T[]): T[] =>
      all.flatMap((one) => {
        const range = rangeNow(one.range);
        return range ? [{ ...one, range }] : [];
      });
    sheet.tables = sheet.tables.flatMap((table) => {
      const now = moved(table.area);
      return now ? [{ ...table, area: now }] : [];
    });
    sheet.rules = follow(sheet.rules);
    sheet.options = follow(sheet.options);
    [sheet.filter] = follow(sheet.filter ? [sheet.filter] : []);
    sheet.pivots = sheet.pivots?.flatMap((range) => rangeNow(range) ?? []);
    touch(sheet);
    unsettled = true;
  }

  const order = (value: Cell) =>
    value === null
      ? 4
      : isError(value)
        ? 3
        : typeof value === 'boolean'
          ? 2
          : typeof value === 'string'
            ? 1
            : 0;
  function sort(sheet: Sheet, area: Area, by: { column: number; down: boolean }[]) {
    settle();
    const rows = Array.from({ length: rowsOf(area) }, (_, i) => {
      const row = area.top + i;
      const columns = Array.from({ length: columnsOf(area) }, (_one, c) => area.left + c);
      return {
        row,
        values: by.map(({ column }) => shownAt(sheet, row, area.left + column)),
        cells: columns.map((column) => sheet.cells.get(key(row, column))),
      };
    });
    const sorted = [...rows].sort((one, other) => {
      for (const [i, { down }] of by.entries()) {
        const [a, b] = [one.values[i], other.values[i]];
        if (order(a) !== order(b))
          return order(a) === 4 || order(b) === 4 || !down
            ? order(a) - order(b)
            : order(b) - order(a);
        const difference =
          typeof a === 'string'
            ? a.toLowerCase().localeCompare(String(b).toLowerCase())
            : Number(a) - Number(b);
        if (difference) return down ? -difference : difference;
      }
      return one.row - other.row;
    });
    sorted.forEach(({ row, cells }, i) =>
      cells.forEach((cell, c) => {
        const at = key(area.top + i, area.left + c);
        if (!cell) sheet.cells.delete(at);
        else {
          sheet.cells.set(at, cell);
          if (cell.formula && area.top + i !== row)
            setFormula(cell, shifted(cell.formula, area.top + i - row, 0));
        }
      }),
    );
    altered(area);
  }

  const READS: Step['do'][] = ['cells', 'looks', 'select'];
  function carryOut(step: Step): Reply {
    const refused = book.refuse?.(step);
    if (refused) throw new Error(refused);
    if (step.do === 'addSheet') {
      if (sheetNamed(step.name)) throw new Error(`There is a sheet ${step.name} already.`);
      const at = step.after ? book.sheets.indexOf(sheetOf(step.after)) + 1 : book.sheets.length;
      book.sheets.splice(at, 0, empty(step.name));
      return { name: step.name };
    }
    if (step.do === 'removeSheet' || step.do === 'renameSheet') {
      const sheet = sheetOf(step.name);
      const lost = step.do === 'removeSheet';
      if (lost && book.sheets.length < 2) throw new Error('A workbook needs a sheet.');
      settle();
      const own = sheet.name.toLowerCase();
      if (lost) book.sheets.splice(book.sheets.indexOf(sheet), 1);
      else sheet.name = step.to;
      for (const other of book.sheets)
        for (const cell of other.cells.values()) {
          if (!cell.formula) continue;
          cell.needs = undefined;
          const next = withSheets(cell.formula, (name) =>
            name.toLowerCase() === own ? (lost ? undefined : step.to) : name,
          );
          if (next === cell.formula) continue;
          const { stale } = cell;
          setFormula(cell, next);
          cell.stale = lost || stale;
          touch(other);
          unsettled = true;
        }
      if (book.active === step.name) book.active = lost ? book.sheets[0].name : step.to;
      return {};
    }
    const sheet = sheetOf(step.sheet);
    if (sheet.locked && !READS.includes(step.do))
      throw new Error(`The sheet ${sheet.name} is protected.`);
    const area = 'range' in step && step.range ? areaIn(sheet.name, step.range) : undefined;
    switch (step.do) {
      case 'cells': {
        settle();
        const { top, left } = area!;
        const formulas: [number, number, string][] = [];
        const unknown: [number, number][] = [];
        const values = Array.from({ length: rowsOf(area!) }, (_, r) =>
          Array.from({ length: columnsOf(area!) }, (_one, c) => {
            const cell = sheet.cells.get(key(top + r, left + c));
            if (cell?.formula) {
              formulas.push([r, c, cell.formula]);
              if (draft && cell.value === undefined) unknown.push([r, c]);
            }
            return shownAt(sheet, top + r, left + c);
          }),
        );
        const formats = blocks(
          area!,
          (row, column) => sheet.cells.get(key(row, column))?.look.number ?? 'General',
        );
        return {
          ...{ values, formulas },
          formats: formats.map(({ range, value }) => ({ range, code: value })),
          ...(unknown.length && { unknown }),
        };
      }
      case 'looks':
        return {
          blocks: blocks(
            area!,
            (row, column) => lookAt(sheet, row, column, step.keys),
            (one, other) => JSON.stringify(one) === JSON.stringify(other),
          ).map(({ range, value }) => ({ range, look: value })),
        };
      case 'write':
        step.cells.forEach((row, r) =>
          row.forEach((entry, c) => enter(sheet, area!.top + r, area!.left + c, entry)),
        );
        altered(area!);
        return {};
      case 'style': {
        // Of whole columns and rows only what may have something in it.
        const { rows, columns } = extentOf(sheet);
        const bottom = Math.min(area!.bottom, Math.max(rows, area!.top + 10_000));
        const right = Math.min(area!.right, Math.max(columns, area!.left + 100));
        const { lines, ...look } = step.look;
        for (let row = area!.top; row <= bottom; row++)
          for (let column = area!.left; column <= right; column++) {
            const cell = cellOf(sheet, row, column);
            cell.look = { ...cell.look, ...look };
            if (!lines) continue;
            // The lines of a range are those around it and between its cells.
            const own = {
              top: row === area!.top ? lines.top : lines.rows,
              bottom: row === area!.bottom ? lines.bottom : lines.rows,
              left: column === area!.left ? lines.left : lines.columns,
              right: column === area!.right ? lines.right : lines.columns,
            };
            const next = Object.entries({ ...cell.look.lines, ...given(own) });
            cell.look.lines = Object.fromEntries(next.filter(([, line]) => line !== 'none'));
          }
        sheet.version++;
        return {};
      }
      case 'likewise': {
        const from = areaIn(sheet.name, step.from);
        for (let row = area!.top; row <= area!.bottom; row++)
          for (let column = area!.left; column <= area!.right; column++) {
            const own = from.top + row - area!.top;
            const other = sheet.cells.get(key(own, from.left + column - area!.left));
            cellOf(sheet, row, column).look = other?.look ?? {};
          }
        sheet.version++;
        return {};
      }
      case 'width': {
        if (draft) return {};
        settle();
        const { left, right } = area!;
        const longest = new Map<number, number>();
        for (const at of sheet.cells.keys()) {
          const [row, column] = placeOf(at);
          if (column < left || column > right) continue;
          const { length } = String(shownAt(sheet, row, column) ?? '');
          longest.set(column, Math.max(longest.get(column) ?? 0, length));
        }
        const widths: number[] = [];
        for (let column = left; column <= Math.min(right, left + 500); column++) {
          const before = sheet.widths.get(column) ?? 8;
          widths.push(before);
          sheet.widths.set(
            column,
            step.to === 'fit'
              ? Math.max(before, Math.min(60, (longest.get(column) ?? 0) + 2))
              : step.to[column - left],
          );
        }
        return { widths };
      }
      case 'insert':
      case 'delete':
        shift([shiftOf(step)!]);
        return {};
      case 'sort':
        sort(sheet, area!, step.by);
        return {};
      case 'addTable': {
        const taken = book.sheets.flatMap(({ tables }) =>
          tables.map(({ name }) => name.toLowerCase()),
        );
        let name = step.name;
        while (!name || (!step.name && taken.includes(name.toLowerCase()))) name = `Table${++last}`;
        if (taken.includes(name.toLowerCase()))
          throw new Error(`There is a table ${name} already.`);
        sheet.tables.push({ name, area: area!, style: step.style });
        nameColumns(sheet, area!);
        return { name };
      }
      case 'removeTable':
      case 'resizeTable': {
        const table = sheet.tables.find(({ name }) => name === step.name);
        if (!table) throw new Error(`There is no table ${step.name}.`);
        if (step.do === 'resizeTable') resize(sheet, table, area!);
        else sheet.tables = sheet.tables.filter((one) => one !== table);
        sheet.version++;
        return {};
      }
      case 'totals': {
        const table = sheet.tables.find(({ name }) => name === step.name);
        if (!table) throw new Error(`There is no table ${step.name}.`);
        if (Boolean(table.totals) === step.on) return {};
        const { area: own } = table;
        const row = own.bottom + (step.on ? 1 : 0);
        shift([{ area: { ...own, top: row, bottom: row }, added: step.on, along: 'rows' }]);
        // The table is another object by now.
        const now = sheet.tables.find(({ name }) => name === step.name)!;
        now.totals = step.on;
        if (!step.on) return {};
        now.area = { ...own, bottom: row };
        // Excel names the row and adds up the last column.
        const last = { ...own, top: own.top + 1, left: own.right };
        enter(sheet, row, own.left, 'Total');
        enter(sheet, row, own.right, `=SUBTOTAL(109,${addressOf(last, false)})`);
        altered({ ...own, top: row, bottom: row });
        return {};
      }
      case 'addChart': {
        const name = `Chart ${++last}`;
        sheet.charts.push({ ...step.chart, name });
        return { name };
      }
      case 'removeChart':
        if (!sheet.charts.some(({ name }) => name === step.name))
          throw new Error(`There is no chart ${step.name}.`);
        sheet.charts = sheet.charts.filter(({ name }) => name !== step.name);
        return {};
      case 'changeChart': {
        const chart = sheet.charts.find(({ name }) => name === step.name);
        if (!chart) throw new Error(`There is no chart ${step.name}.`);
        const before = { type: chart.type, title: chart.title ?? '' };
        if (step.type) chart.type = step.type;
        if (step.title !== undefined) chart.title = step.title;
        return { chart: before };
      }
      case 'addRule': {
        const name = `rule-${++last}`;
        sheet.rules.push({ id: name, range: step.range, rule: step.rule });
        return { name };
      }
      case 'removeRule':
        sheet.rules = sheet.rules.filter((one) => one.id !== step.id);
        return {};
      case 'options': {
        const on = ({ range }: { range: string }) => areaIn(sheet.name, range);
        const own = sheet.options.find((one) => contains(on(one), area!));
        sheet.options = sheet.options.flatMap((one) =>
          without(on(one), area!).map((rest) => ({ ...one, range: addressOf(rest, false) })),
        );
        if (step.list) sheet.options.push({ range: step.range, list: step.list });
        return { list: own?.list ?? null };
      }
      case 'freeze': {
        const before = sheet.frozen ?? { rows: 0, columns: 0 };
        const { rows, columns } = step;
        sheet.frozen = rows || columns ? { rows, columns } : undefined;
        return { frozen: before };
      }
      case 'filter': {
        const before = sheet.filter?.range ?? null;
        sheet.filter = step.range
          ? { range: step.range, hides: Boolean(step.by?.length), by: step.by }
          : undefined;
        return { range: before };
      }
      case 'select':
        book.active = sheet.name;
        book.selected = [step.range];
        return {};
    }
  }
  /** Steps one after the other. Rows that go in many places go at once. */
  function carryAll(steps: Step[], replies: Reply[]) {
    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      const own = shiftOf(step);
      const together = [own!];
      while (own && !own.added && !book.refuse) {
        const next = steps[i + together.length] && shiftOf(steps[i + together.length]);
        const same =
          next &&
          !next.added &&
          next.along === own.along &&
          next.area.sheet === own.area.sheet &&
          (own.along === 'rows'
            ? next.area.left === own.area.left && next.area.right === own.area.right
            : next.area.top === own.area.top && next.area.bottom === own.area.bottom);
        if (!same) break;
        together.push(next);
      }
      if (together.length > 1 && !sheetOf(own!.area.sheet).locked) {
        shift(together);
        replies.push(...together.map(() => ({})));
        i += together.length - 1;
      } else replies.push(carryOut(step));
      for (const one of steps.slice(i + 1 - together.length, i + 1))
        if (!READS.includes(one.do)) {
          const where =
            'sheet' in one ? `${one.sheet}${'range' in one ? `!${one.range}` : ''}` : one.name;
          book.log.push(`${one.do} ${where}`);
        }
    }
  }

  const infoOf = (sheet: Sheet): SheetInfo => {
    const { rows, columns, top, left } = extentOf(sheet);
    return {
      name: sheet.name,
      ...(rows && {
        used: addressOf({ sheet: sheet.name, top, left, bottom: rows, right: columns }, false),
      }),
      ...(sheet.hidden && { hidden: true }),
      ...(sheet.locked && { locked: true }),
      tables: sheet.tables.map(({ name, area, totals }) => ({
        ...{ name, range: addressOf(area, false) },
        ...(totals && { totals }),
      })),
      charts: sheet.charts.map(({ name, title, type }) => ({ name, title, type })),
      ...(sheet.pivots?.length && { pivots: sheet.pivots }),
      ...(sheet.frozen && { frozen: sheet.frozen }),
      ...(sheet.filter && { filter: { range: sheet.filter.range, hides: sheet.filter.hides } }),
    };
  };
  const book: MemoryWorkbook = {
    log: [],
    sheets,
    active: base.active,
    selected: base.selected,
    type(address, entry) {
      const area = parseArea(address, book.active)!;
      enter(sheetOf(area.sheet), area.top, area.left, entry);
      altered(cellAt(sheetOf(area.sheet).name, area.top, area.left));
    },
    info(): BookInfo {
      const { active, selected } = book;
      return { ...base, sheets: book.sheets.map(infoOf), active, selected: [...selected] };
    },
    versionOf(sheet) {
      settle();
      return sheetOf(sheet).version;
    },
    carryOut(steps) {
      const replies: Reply[] = [];
      const before = book.log.length;
      carryAll(steps, replies);
      if (book.log.length > before) book.onChange?.();
      return replies;
    },
    async overview() {
      return book.info();
    },
    async run(steps, asked) {
      const replies: Reply[] = [];
      if (asked !== base.id) return { replies, failed: 'Another workbook is in front.' };
      const { length } = book.log;
      const at = () => [book.active, ...book.selected].join();
      const before = at();
      try {
        carryAll(steps, replies);
        return { replies };
      } catch (error) {
        return { replies, failed: (error as Error).message };
      } finally {
        if (book.log.length > length || at() !== before) book.onChange?.();
      }
    },
  };
  return book;
}

export function memoryWorkbook(start: MemorySheet[]): MemoryWorkbook {
  const sheets = start.map(({ name, cells, hidden, locked, formats = {} }): Sheet => {
    const sheet: Sheet = { ...empty(name), hidden };
    const book = bookOf([sheet], { ...BASE, active: name }, false);
    // What stands there already is what it is: a text stays one.
    const entries = cells.map((row) =>
      row.map((entry) =>
        typeof entry === 'string' && !entry.startsWith('=') && entry !== '' ? `'${entry}` : entry,
      ),
    );
    const columns = Math.max(0, ...entries.map((row) => row.length));
    if (columns) {
      const area = { sheet: name, top: 1, left: 1, bottom: entries.length, right: columns };
      const range = addressOf(area, false);
      const filled = entries.map((row) =>
        Array.from({ length: columns }, (_, c) => row[c] ?? null),
      );
      book.carryOut([{ do: 'write', sheet: name, range, cells: filled }]);
    }
    for (const [range, number] of Object.entries(formats))
      book.carryOut([{ do: 'style', sheet: name, range, look: { number } }]);
    return { ...sheet, locked, version: 0 };
  });
  return bookOf(sheets, { ...BASE, active: start[0].name }, false);
}
const BASE: BookInfo = { id: 'book', name: 'Demo.xlsx', sheets: [], active: '', selected: ['A1'] };

/** A workbook as it was read, in which changes can be tried out. */
export function draftOf(info: BookInfo, grids: Map<string, Grid>): MemoryWorkbook {
  const looks = new Map<string, Look>();
  const lookOf = (number: string) => {
    const known = looks.get(number) ?? (number === 'General' ? {} : { number });
    looks.set(number, known);
    return known;
  };
  const sheets = info.sheets.map((own): Sheet => {
    const { name, tables, used: filled, ...rest } = own;
    const sheet: Sheet = {
      ...{ ...empty(name), ...rest },
      charts: [...own.charts] as Sheet['charts'],
      tables: tables.map((table) => ({ ...table, area: parseArea(table.range, name)! })),
    };
    const grid = grids.get(name);
    const used = filled ? parseArea(filled, name)! : undefined;
    if (!grid) return used ? { ...sheet, known: 0, rows: used.bottom } : sheet;
    const { top, left, bottom, right } = grid.area;
    for (let row = top; row <= bottom; row++)
      for (let column = left; column <= right; column++) {
        const [value, formula] = [grid.value(row, column), grid.formula(row, column)];
        const look = lookOf(grid.format(row, column));
        if (value === null && !formula && !look.number) continue;
        sheet.cells.set(key(row, column), {
          value: grid.isUnknown(row, column) ? undefined : value,
          ...(formula && { formula }),
          look,
        });
      }
    return used && bottom < used.bottom ? { ...sheet, known: bottom, rows: used.bottom } : sheet;
  });
  return bookOf(sheets, info, true);
}
