import { dateOrder, TIDIES, tidied, type Tidy } from '../../workbook/clean';
import { dateFormatOf, evaluate } from '../../workbook/calc';
import type { Grid } from '../../workbook/grid';
import { plainly } from '../../workbook/labels';
import { codeFor, dateIn, isDateFormat, kept, numberIn } from '../../workbook/numbers';
import { CODES, FIGURE, type BlockInfo } from '../../workbook/profile';
import { columnNamed } from '../../workbook/query';
import {
  addressOf,
  adjusted,
  anchored,
  areaNow,
  cellAt,
  columnName,
  columnsOf,
  contains,
  mapped,
  MOST_COLUMNS,
  MOST_ROWS,
  overlaps,
  referencesIn,
  parseArea,
  relativeTo,
  rowsOf,
  sheetPrefix,
  shifted,
  sizeOf,
  stretched,
  type Area,
  type Shift,
} from '../../workbook/refs';
import { isError, type Cell, type Entry, type Step } from '../../workbook/types';
import {
  areaIn,
  blockIn,
  columnIn,
  fieldsOf,
  needless,
  refuse,
  stepOn,
  writable,
  type Calculation,
  type CellChange,
  type Desk,
  type Fields,
  type Made,
} from './changes';
import {
  around,
  belowNames,
  formulaFor,
  formulaIn,
  literalOf,
  rowFormula,
  tableNear,
  withNames,
} from './formula';
import { sheetNamed } from './read';
import { figureIn, isSingle, RATE } from './totals';

/** As many cells as one change may write. */
const MOST_WRITTEN = 100_000;
export const gridOf = ({ read }: Desk, sheet: string): Grid =>
  read.grids.get(sheet) ?? refuse(`the sheet “${sheet}” hasn’t been read. Ask for it in read`);

/** How a date that a formula gives has to look: like the one it starts from. */
export const dateCode = ({ read }: Desk, formula: string, sheet: string): string | undefined =>
  dateFormatOf(formula, sheet, (area) => {
    const grid = read.grids.get(sheetNamed(read.info, area.sheet)?.name ?? '');
    if (!grid) return undefined;
    // Of a whole column the first cells are a title and names, and the last one may be a total.
    const last = Math.min(area.bottom, grid.area.bottom);
    return [last, last - 1, area.top + 1]
      .filter((row) => row >= area.top && row <= last)
      .map((row) => grid.format(row, area.left))
      .find(isDateFormat);
  });
/**
 * A formula for many rows, in which what every row looks into stays: ranges on other sheets, and
 * all rows of a table. A model often forgets the $, and the rows below would miss some of it.
 */
export const filledDown = ({ read }: Desk, formula: string, sheet: string): string =>
  anchored(
    formula,
    sheet,
    (own) =>
      own.sheet.toLowerCase() !== sheet.toLowerCase() ||
      (read.blocks.get(sheet) ?? []).some(
        ({ body, area, header }) =>
          own.left >= area.left &&
          own.right <= area.right &&
          [header, area.top, body.top].includes(own.top) &&
          [body.bottom, area.bottom].includes(own.bottom),
      ),
  );

/** What the model gives for a cell, as it is written there, and the format it needs. */
function entryOf(
  desk: Desk,
  given: unknown,
  place: Area,
  near?: { kind?: string; format?: string },
): { entry: Entry; format?: string } {
  if (given === null || given === undefined) return { entry: null };
  if (typeof given === 'number' || typeof given === 'boolean') return { entry: given };
  const written = typeof given === 'string' ? given : JSON.stringify(given);
  const literal = literalOf(written);
  if (typeof literal === 'number') return { entry: literal };
  const text = literal ?? written;
  const format = near?.format ?? 'General';
  if (literal === undefined && /^\s*[=＝]/.test(text)) {
    const entry = formulaFor(desk, formulaIn(desk, text, place.sheet), place);
    const code = isDateFormat(format) ? undefined : dateCode(desk, entry, place.sheet);
    return { entry, ...(code && { format: code }) };
  }
  if (/^\d{4}-\d{1,2}-\d{1,2}(?:[ T]\d{1,2}:\d{2})?$/.test(text.trim())) {
    const [day, time] = text.trim().split(/[ T]/);
    const date = dateIn(day);
    if (date && 'value' in date) {
      const [hours, minutes] = (time ?? '0:0').split(':').map(Number);
      return {
        entry: date.value + (hours * 60 + minutes) / 1440,
        ...(!isDateFormat(format) && { format: codeFor(time ? 'datetime' : 'date') }),
      };
    }
  }
  // “1,200” in a column of numbers is one.
  const number = near?.kind === 'number' ? numberIn(text) : undefined;
  return { entry: number ? number.value : kept(text) };
}

/** A row that is given with the names of its columns, as the cells of an area. */
function namedRow(row: object, area: Area, block: BlockInfo | undefined): unknown[] {
  const cells = Object.entries(row).map(([name, value]) => ({
    column: block && columnNamed(block, name),
    value: value as unknown,
  }));
  const fits = cells.every(
    ({ column }) => column !== undefined && column >= area.left && column <= area.right,
  );
  if (!fits) return cells.map(({ value }) => value);
  return Array.from(
    { length: columnsOf(area) },
    (_, c) => cells.find(({ column }) => column === area.left + c)?.value ?? null,
  );
}
export const isDay = (value: unknown): value is string =>
  typeof value === 'string' && /^\d{4}-\d{1,2}-\d{1,2}$/.test(value.trim());
/**
 * Whether a column of a new table has numbers. Those in quotes are some as well, but for what names
 * something, as the first column does.
 */
export function hasNumbers(values: unknown[], header: string, isFirst: boolean): boolean {
  const own = values.filter((one) => one !== null && one !== undefined && one !== '');
  return (
    own.some((one) => typeof one === 'number' || /^\s*[=＝]/.test(String(one))) ||
    (own.length > 0 &&
      !isFirst &&
      !CODES.test(header) &&
      own.every((one) => !isDay(one) && numberIn(String(one))))
  );
}
/** Rows of values as they are given: rows of cells, one row, or one column. */
function matrixOf(given: unknown, area: Area, block: BlockInfo | undefined): unknown[][] {
  const all = (Array.isArray(given) ? given : [given]).map((one: unknown) =>
    typeof one === 'object' && one !== null && !Array.isArray(one)
      ? namedRow(one, area, block)
      : one,
  );
  if (all.every(Array.isArray)) return all as unknown[][];
  if (all.some(Array.isArray)) return all.map((row) => [row].flat());
  return rowsOf(area) === 1 && (columnsOf(area) > 1 || all.length > 1)
    ? [all]
    : all.map((one) => [one]);
}

/** The runs of filled places in a column of entries, so that a long column with few changes stays short. */
function writesOf(sheet: string, cells: { row: number; column: number; entry: Entry }[]): Step[] {
  const steps: Step[] = [];
  const sorted = [...cells].sort((a, b) => a.column - b.column || a.row - b.row);
  let run: typeof sorted = [];
  const close = () => {
    if (!run.length) return;
    const [first] = run;
    const last = run[run.length - 1];
    const entries: Entry[][] = Array.from({ length: last.row - first.row + 1 }, () => [null]);
    for (const { row, entry } of run) entries[row - first.row] = [entry];
    const area = {
      sheet,
      top: first.row,
      left: first.column,
      bottom: last.row,
      right: first.column,
    };
    steps.push({ do: 'write', ...stepOn(area), cells: entries });
    run = [];
  };
  for (const one of sorted) {
    const last = run[run.length - 1];
    if (last && (last.column !== one.column || one.row - last.row > 20)) close();
    run.push(one);
  }
  close();
  return steps;
}
export const fit = (area: Area): Step => ({ do: 'width', ...stepOn(area), to: 'fit' });
export const numberStep = (area: Area, code: string): Step => ({
  do: 'style',
  ...stepOn(area),
  look: { number: code },
});
/** The code of the format that is asked for, or none. */
export function formatOf(desk: Desk, given: unknown): string | undefined {
  if (given === undefined || given === null || given === '') return undefined;
  return (
    codeFor(String(given), desk.currency) ??
    refuse(
      `“${String(given)}” is no number format. Use general, integer, number, percent, currency, date, text or a code such as #,##0.0`,
    )
  );
}

/** The table that cells are in, or beside which they are. */
function blockBeside({ read }: Desk, area: Area): BlockInfo | undefined {
  const blocks = read.blocks.get(area.sheet) ?? [];
  const beside = blocks
    .filter(({ body }) => area.top >= body.top && area.top <= body.bottom)
    .map((block) => ({
      block,
      far: Math.max(block.area.left - area.right, area.left - block.area.right),
    }))
    .sort((a, b) => a.far - b.far);
  return blocks.find((one) => overlaps(one.area, area)) ?? beside[0]?.block;
}

/**
 * One formula for each column of a range, to be filled over its rows: side by side, or each in a
 * row of its own, as models also write it.
 */
function acrossIn(values: unknown, area: Area): string[] | undefined {
  const [rows, columns] = [rowsOf(area), columnsOf(area)];
  if (!Array.isArray(values) || rows < 2) return undefined;
  const all = values.map((row: unknown) => [row].flat());
  const isAcross =
    (all.length === 1 && all[0].length === columns) ||
    (all.length === columns && rows !== columns && all.every((row) => row.length === 1));
  const flat = all.flat();
  const areFormulas = flat.every((one) => typeof one === 'string' && /^\s*[=＝]/.test(one));
  return isAcross && areFormulas ? (flat as string[]) : undefined;
}

/** Whether two formulas have no column in common. */
function areApart(one: string, other: string, sheet: string): boolean {
  const [before, after] = [one, other].map((formula) => referencesIn(formula, sheet));
  const share = before.some((a) =>
    after.some((b) => a.sheet === b.sheet && a.left <= b.right && a.right >= b.left),
  );
  return before.length > 0 && after.length > 0 && !share;
}
/** The cells that are to be written, and the table they are in or beside. */
function cellsMeant(desk: Desk, op: Fields): { area: Area; block: BlockInfo | undefined } {
  const where = op.range ?? op.cell;
  let area = writable(desk, areaIn(desk, where));
  const block = blockBeside(desk, area);
  // A whole column is meant without its name and its total.
  if (block?.header !== undefined && /^(?:.*!)?\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$/i.test(String(where)))
    area = { ...area, top: block.body.top, bottom: block.body.bottom };
  // So is one formula, or one value, for a range that takes in the name: it begins with the values.
  // Of several there are as many as it has rows.
  const { header, body } = block ?? {};
  const given = Array.isArray(op.values) ? (op.values as unknown[]) : undefined;
  const isShort =
    given?.length === rowsOf(area) - 1 &&
    rowsOf(area) > 2 &&
    plainly([given[0]].flat()[0] as Cell) !==
      plainly(gridOf(desk, area.sheet).value(area.top, area.left));
  if (
    (op.values === undefined || isShort) &&
    body &&
    header !== undefined &&
    area.top === header &&
    area.bottom >= body.top &&
    overlaps(body, area)
  )
    area = { ...area, top: body.top };
  return { area, block };
}

/**
 * A formula for cells that is about what is in them, such as =ROUND(B2,1) for B2. It can't stand
 * there: each cell gets what it gives, and a formula that is there goes into it.
 */
export function inPlace(desk: Desk, op: Fields): Made | undefined {
  if (typeof op.formula !== 'string') return undefined;
  const { area } = cellsMeant(desk, op);
  const { sheet } = area;
  const place = cellAt(sheet, area.top, area.left);
  const given = formulaIn(desk, op.formula, sheet);
  const about = tableNear(desk, given, place);
  const inRow = about && area.top >= about.body.top && area.top <= about.body.bottom;
  const plain = inRow ? withNames(desk, given, about, area.top) : given;
  const named = rowsOf(area) > 1 ? belowNames(plain, about, place) : plain;
  const isOwn = (one: Area) => one.sheet === sheet && contains(one, place);
  const own = referencesIn(named, sheet).filter(isOwn);
  if (!own.length || own.some((one) => sizeOf(one) > 1)) return undefined;
  const first = formulaFor(desk, named, place, { inPlace: true });
  const grid = gridOf(desk, sheet);
  const { grids } = desk.read;
  const book = {
    cell: (name: string, row: number, column: number) =>
      grids.get(sheetNamed(desk.read.info, name)?.name ?? '')?.value(row, column),
    extent: (name: string) => {
      const all = grids.get(sheetNamed(desk.read.info, name)?.name ?? '')?.area;
      return all && { rows: all.bottom, columns: all.right };
    },
  };
  const cells: CellChange[] = [];
  const entries: { row: number; column: number; entry: Entry }[] = [];
  for (let row = area.top; row <= Math.min(area.bottom, grid.area.bottom); row++)
    for (let column = area.left; column <= Math.min(area.right, grid.area.right); column++) {
      const from = grid.value(row, column);
      if (from === null || isError(from)) continue;
      const formula = shifted(first, row - area.top, column - area.left);
      const to = evaluate(formula, { sheet, row, column }, book);
      if (to === undefined)
        return refuse(
          `${first.slice(0, 200)} is about its own cell, and can’t be worked out here. For numbers there is compute, for texts clean, and anything else goes into a new column`,
        );
      const there = grid.formula(row, column);
      // An error is no better than what is there. A formula may give something else tomorrow.
      if (isError(to) || (to === from && !there)) continue;
      cells.push({ at: cellAt(sheet, row, column), from, to });
      entries.push({ row, column, entry: there ? wrapped(formula, there, row, column) : kept(to) });
    }
  if (!cells.length) needless(`${addressOf(area)} is like that already`);
  const code = formatOf(desk, op.format) ?? dateCode(desk, first, sheet);
  return {
    kind: 'compute',
    ...{ area, cells, what: { formula: first }, at: area },
    steps: [...(code ? [numberStep(area, code)] : []), ...writesOf(sheet, entries)],
  };
}
/** A formula with the one that stands in its cell in place of that. */
function wrapped(formula: string, there: string, row: number, column: number): string {
  const cell = new RegExp(
    `"[^"]*"|(^|[^\\p{L}\\p{N}_.!$:])\\$?${columnName(column)}\\$?${row}(?![\\p{L}\\p{N}_.(:!])`,
    'giu',
  );
  return formula.replace(cell, (all, before?: string) =>
    before === undefined ? all : `${before}(${there.slice(1)})`,
  );
}

export function set(desk: Desk, op: Fields): Extract<Made, { kind: 'set' }> {
  const { area: meant, block } = cellsMeant(desk, op);
  let area = meant;
  const { sheet } = area;
  const grid = gridOf(desk, sheet);
  const nearOf = (row: number, column: number) => ({
    kind:
      block && row >= block.body.top
        ? block.columns.find((one) => one.column === column)?.kind
        : undefined,
    format: grid.format(row, column),
  });
  const code = formatOf(desk, op.format);
  let entries: Entry[][];
  let formula: string | undefined;
  const formats: Step[] = [];
  /** The formula of a cell in the first row, and a format where it gives a date. */
  const firstOf = (given: string, column: number) => {
    const place = cellAt(sheet, area.top, column);
    const own = formulaIn(desk, given, sheet);
    const about = tableNear(desk, own, place) ?? block;
    const inRow = about && area.top >= about.body.top && area.top <= about.body.bottom;
    const named = inRow ? withNames(desk, own, about, area.top) : own;
    const checked = formulaFor(
      desk,
      rowsOf(area) > 1 ? belowNames(named, about, place) : named,
      place,
    );
    const first = rowsOf(area) > 1 ? filledDown(desk, checked, sheet) : checked;
    const dated = isDateFormat(grid.format(area.top, column))
      ? undefined
      : dateCode(desk, first, sheet);
    return { first, dated };
  };
  if (rowsOf(area) * columnsOf(area) > MOST_WRITTEN)
    refuse(`${addressOf(area)} has too many cells for one change`);
  const across = acrossIn(op.values, area);
  if (across) {
    const columns = across.map((text, c) => firstOf(text, area.left + c));
    columns.forEach(({ dated }, c) => {
      const own = { ...area, left: area.left + c, right: area.left + c };
      if (dated) formats.push(numberStep(own, dated));
    });
    entries = Array.from({ length: rowsOf(area) }, (_, r) =>
      columns.map(({ first }) => shifted(first, r, 0)),
    );
  } else if (typeof op.formula === 'string') {
    const { first, dated } = firstOf(op.formula, area.left);
    formula = first;
    if (dated) formats.push(numberStep(area, dated));
    entries = Array.from({ length: rowsOf(area) }, (_, r) =>
      Array.from({ length: columnsOf(area) }, (_one, c) => shifted(formula!, r, c)),
    );
  } else {
    if (op.values === undefined && op.value === undefined)
      refuse('it needs value, values or formula');
    const given = op.values === undefined ? undefined : matrixOf(op.values, area, block);
    if (given) {
      const [rows, columns] = [given.length, Math.max(...given.map((row) => row.length))];
      if (rowsOf(area) === 1 && columnsOf(area) === 1) {
        const first = area;
        area = writable(desk, {
          ...area,
          bottom: area.top + rows - 1,
          right: area.left + columns - 1,
        });
        // Only the first cell was named: the others have to be free.
        const others = [
          { ...area, bottom: area.top, left: area.left + 1 },
          { ...area, top: area.top + 1 },
        ].filter((one) => rowsOf(one) > 0 && columnsOf(one) > 0);
        if (others.some((one) => !grid.isFree(one)))
          refuse(
            `the values need ${addressOf(area)}, where there is something already. Name the whole range if that may be overwritten, and ${addressOf(first, false)} isn’t enough`,
          );
      } else if (rows !== rowsOf(area) || columns !== columnsOf(area))
        refuse(
          `values has ${rows} rows and ${columns} columns, and ${addressOf(area)} has ${rowsOf(area)} and ${columnsOf(area)}${rows * columns === 1 ? '. One value for all of them, in place of what is there, is "value"' : ''}`,
        );
    }
    if (rowsOf(area) * columnsOf(area) > MOST_WRITTEN)
      refuse(`${addressOf(area)} has too many cells for one change`);
    // A table that is new, with its names above it.
    const [heads, ...others] = (!block && given) || [];
    const isTable = others.length > 0 && heads.every((one) => typeof one === 'string');
    const kindOf = (r: number, c: number) =>
      isTable &&
      r > 0 &&
      hasNumbers(
        others.map((row) => row[c]),
        String(heads[c]),
        c === 0,
      )
        ? { kind: 'number' }
        : {};
    entries = Array.from({ length: rowsOf(area) }, (_, r) =>
      Array.from({ length: columnsOf(area) }, (_one, c) => {
        const [row, column] = [area.top + r, area.left + c];
        const { entry, format } = entryOf(
          desk,
          given ? given[r][c] : op.value,
          cellAt(sheet, row, column),
          { ...nearOf(row, column), ...kindOf(r, c) },
        );
        if (format && !code) formats.push(numberStep(cellAt(sheet, row, column), format));
        return entry;
      }),
    );
  }
  const long = entries
    .flat()
    .some((entry) => typeof entry === 'string' && !entry.startsWith('=') && entry.length > 40);
  // What the person has written there in the meantime stays.
  let stay = 0;
  const theirs = desk.keep.flatMap((one) => areaNow(one, desk.shifts) ?? []);
  if (theirs.length)
    entries = entries.map((row, r) =>
      row.map((entry, c) => {
        const cell = cellAt(sheet, area.top + r, area.left + c);
        if (entry === null || !theirs.some((one) => overlaps(one, cell))) return entry;
        stay++;
        return null;
      }),
    );
  const isSame = entries.every((row, r) =>
    row.every((entry, c) => {
      const [at, column] = [area.top + r, area.left + c];
      const there = grid.formula(at, column) ?? grid.value(at, column);
      return entry === null || entry === there || (entry === '' && there === null);
    }),
  );
  if (isSame && !code && !formats.length && !stay) needless(`${addressOf(area)} has that already`);
  // Formulas that become what they gave, or something else, and what else is written over.
  let lost = 0;
  let over = 0;
  entries.forEach((row, r) =>
    row.forEach((entry, c) => {
      if (entry === null) return;
      const [at, column] = [area.top + r, area.left + c];
      const [there, before] = [grid.value(at, column), grid.formula(at, column)];
      const isFormula = typeof entry === 'string' && entry.startsWith('=');
      if (before && !isFormula) lost++;
      // A formula that is put right is still about some of the same columns.
      else if (before) over += areApart(before, String(entry), sheet) ? 1 : 0;
      // What was there may be a part of it: 12 becomes 12 kg.
      else if (there !== null && !String(entry).includes(String(there))) over++;
    }),
  );
  return {
    kind: 'set',
    ...{ area, entries, at: area },
    ...(formula && { formula }),
    ...(lost && { lost }),
    ...(over && { over }),
    ...(stay && { kept: stay }),
    steps: [
      ...(code ? [numberStep(area, code)] : formats),
      { do: 'write', ...stepOn(area), cells: entries },
      ...(long || columnsOf(area) > 40 ? [] : [fit(area)]),
    ],
  };
}

/** Formulas that put texts together or take them apart. */
const TEXTS =
  /&|^=\s*(?:IFERROR\s*\(\s*)?(?:LEFT|RIGHT|MID|TEXT|UPPER|LOWER|PROPER|TRIM|SUBSTITUTE|REPLACE|CONCAT\w*|TEXTJOIN|REPT)\s*\(/i;
/**
 * What stands in a row of totals under a new column: a sum as under the others, or the same formula
 * for the totals. `formula` is that of the first row before there was room for the column.
 */
function totalFor(
  grid: Grid,
  block: BlockInfo,
  total: number,
  column: number,
  { name, formula, code }: { name: string; formula?: string; code: string },
): { entry: Entry; ofOthers?: boolean } {
  // Texts have no sum.
  if (formula && TEXTS.test(formula.replace(/"[^"]*"/g, ''))) return { entry: null };
  const { body, columns, area } = block;
  const own = formula && shifted(formula, total - body.top, 0);
  const needs = own
    ? referencesIn(own, area.sheet).filter((one) => one.sheet === area.sheet && one.top === total)
    : [];
  // It has the figure that those it is made of have.
  const figures = columns.filter(
    (one) =>
      FIGURE.test(grid.formula(total, one.column) ?? '') &&
      (!formula || needs.some(({ left }) => left === one.column)),
  );
  if (!figures.length) return { entry: null };
  const sums = figures.filter((one) => figureIn(grid.formula(total, one.column)) === 'sum');
  const [near] = (sums.length ? sums : figures).slice(-1);
  const like = grid.formula(total, near.column)!;
  const entry = shifted(like, 0, column - near.column);
  // There is an average and a largest one of any.
  const kind = figureIn(like);
  if (kind && kind !== 'sum') return { entry };
  // A share or an average is worked out from the totals, where each cell it needs is one.
  const isShare = /%/.test(code);
  const isSum = ({ left }: Area) => (kind ? sums : figures).some((one) => one.column === left);
  if (own && (isShare || RATE.test(own)) && needs.every(isSum))
    return { entry: own, ofOthers: true };
  // Prices don’t add up.
  return { entry: isShare || isSingle(name) ? null : entry };
}

export function column(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.table ?? op.range ?? op.beside);
  const { area, body, header, table, native = area } = block;
  const { sheet } = area;
  const grid = gridOf(desk, sheet);
  const name =
    typeof op.name === 'string' && op.name.trim() ? op.name.trim() : refuse('name is missing');
  const same = block.columns.find((one) => one.name.toLowerCase() === name.toLowerCase());
  if (same && !same.filled) {
    // It has its name, and nothing else yet. Where it is by now, that name tells.
    const named = sheetPrefix(sheet) + same.name.trim();
    const own = { ...body, left: same.column, right: same.column };
    return desk.shifts.length && !parseArea(named, sheet)
      ? set(desk, { ...op, range: named })
      : set({ ...desk, shifts: [] }, { ...op, range: addressOf(own) });
  }
  if (same) refuse(`there is a column “${name}” already. Change its cells with set`);
  // Before the first one there is none that it comes after.
  const isFirst = /^(?:start|front|first|beginning)$/i.test(String(op.at ?? op.after ?? ''));
  const after = isFirst
    ? area.left - 1
    : op.before !== undefined && op.before !== null
      ? columnIn(desk, block, op.before) - 1
      : op.after === undefined || op.after === null
        ? area.right
        : columnIn(desk, block, op.after);
  const at = after + 1;
  const top = header ?? body.top;
  const { bottom } = area;
  const beside = (column: number): Area => ({ sheet, top, bottom, left: column, right: column });
  // Another table right beside it would grow together with this one.
  const inserted = after < area.right || !grid.isFree(beside(at)) || !grid.isFree(beside(at + 1));
  const own = writable(desk, beside(at));
  const alone =
    grid.isFree({ sheet, top: 1, bottom: top - 1, left: at, right: MOST_COLUMNS }) &&
    grid.isFree({ sheet, top: bottom + 1, bottom: MOST_ROWS, left: at, right: MOST_COLUMNS });
  const shift: Shift = {
    area: alone ? { sheet, top: 1, bottom: MOST_ROWS, left: at, right: at } : own,
    ...{ added: true, along: 'columns' },
  };
  // A formula follows what makes room for its column.
  const moving = inserted ? [shift] : [];
  let written: string | undefined;
  let formula: string | undefined;
  let values: unknown[] = [];
  const count = rowsOf(body);
  if (typeof op.formula === 'string') {
    written = rowFormula(
      desk,
      op.formula,
      block,
      cellAt(sheet, body.top, inserted ? MOST_COLUMNS : at),
    );
    if (count > 1) written = filledDown(desk, written, sheet);
    formula = adjusted(written, sheet, ...moving);
  } else {
    if (op.values === undefined && op.value === undefined)
      refuse('it needs formula, values or value');
    values =
      op.values === undefined ? Array.from({ length: count }, () => op.value) : [op.values].flat(2);
    if (values.length !== count)
      refuse(
        `values has ${values.length} entries, and the table has ${count} rows (${body.top} to ${body.bottom})`,
      );
  }
  const neighbor = block.columns.find((one) => one.column === Math.max(after, area.left))!;
  const nearby = neighbor.formats[0]?.[0] ?? 'General';
  const text = !formula && values.some((one) => typeof one === 'string');
  const code =
    formatOf(desk, op.format) ??
    (written && dateCode(desk, written, sheet)) ??
    (text || neighbor.kind !== 'number' || nearby === '@' || isDateFormat(nearby)
      ? 'General'
      : nearby);
  const formats: Step[] = [];
  const below: Entry[] = Array.from({ length: count }, (_, i) => {
    if (block.emptyRows.includes(body.top + i)) return null;
    if (formula) return shifted(formula, i, 0);
    const place = cellAt(sheet, body.top + i, at);
    const { entry, format } = entryOf(desk, values[i], place, { format: code });
    if (format && op.format === undefined) formats.push(numberStep(place, format));
    return entry;
  });
  const cells: Entry[] = Array.from({ length: bottom - top + 1 }, (_, i) => {
    const row = top + i;
    if (row === header) return kept(name);
    if (row > body.bottom && !text) {
      const { entry, ofOthers } = totalFor(grid, block, row, at, { name, formula: written, code });
      return ofOthers && typeof entry === 'string' ? adjusted(entry, sheet, ...moving) : entry;
    }
    return row >= body.top && row <= body.bottom ? below[row - body.top] : null;
  });
  return {
    kind: 'column',
    ...{ area: own, name, inserted, at: own },
    ...(formula && { formula }),
    steps: [
      ...(inserted
        ? [{ do: 'insert' as const, ...stepOn(shift.area), move: 'right' as const }]
        : []),
      // Between two of its columns it is in the table by itself. With a heading from the beginning
      // Excel gives it none, which would stay when all of this is taken back.
      ...(table && (at > area.right || at === area.left)
        ? [
            { do: 'write' as const, ...stepOn({ ...own, bottom: top }), cells: [[kept(name)]] },
            {
              do: 'resizeTable' as const,
              sheet,
              name: table,
              range: addressOf({ ...native, right: native.right + 1 }, false),
            },
          ]
        : []),
      {
        ...{ do: 'likewise', ...stepOn(own) },
        from: addressOf(beside(at === area.left ? at + 1 : after), false),
      },
      numberStep({ ...own, top: body.top }, code),
      ...formats,
      { do: 'write', ...stepOn(own), cells: cells.map((entry) => [entry]) },
      fit(own),
    ],
  };
}

/**
 * The formulas of the workbook that add up a block's rows, for a block with more of them at its end
 * or its beginning. Those between others are taken in by themselves.
 */
function longer({ read }: Desk, { body }: BlockInfo, added: Area, shifts: Shift[]): Step[] {
  const rows = rowsOf(added);
  const grown = (formula: string, sheet: string) =>
    added.top > body.top
      ? stretched(formula, sheet, body, added.bottom)
      : mapped(formula, sheet, (own) =>
          own.sheet.toLowerCase() === body.sheet.toLowerCase() &&
          own.top === body.top + rows &&
          own.bottom === body.bottom + rows &&
          own.left >= body.left &&
          own.right <= body.right
            ? { ...own, top: body.top }
            : own,
        );
  const steps: Step[] = [];
  for (const [sheet, grid] of read.grids) {
    if (!grid.formulas) continue;
    const { top, left, bottom: last, right } = grid.area;
    for (let row = top; row <= last; row++)
      for (let column = left; column <= right; column++) {
        const formula = grid.formula(row, column);
        if (!formula) continue;
        const now = adjusted(formula, sheet, ...shifts);
        const next = grown(now, sheet);
        const place = areaNow(cellAt(sheet, row, column), shifts);
        if (next !== now && place) steps.push({ do: 'write', ...stepOn(place), cells: [[next]] });
      }
  }
  return steps;
}

/**
 * What has to be put in for new rows below a table: nothing where they and the one after them are
 * free, whole rows where nothing stands beside them.
 */
export function roomFor(grid: Grid, own: Area, needed = false): Area | undefined {
  if (!needed && grid.isFree({ ...own, bottom: own.bottom + 1 })) return undefined;
  const { sheet, top, left, right } = own;
  const alone =
    grid.isFree({ sheet, top, bottom: MOST_ROWS, left: 1, right: left - 1 }) &&
    grid.isFree({ sheet, top, bottom: MOST_ROWS, left: right + 1, right: MOST_COLUMNS });
  return alone ? { ...own, left: 1, right: MOST_COLUMNS } : own;
}

export const append = (desk: Desk, op: Fields): Made =>
  appended(desk, blockIn(desk, op.table ?? op.range ?? op.to), op.rows ?? op.row);
/** Rows at the end of a table, above its total, or before one of its rows. */
export function appended(
  desk: Desk,
  block: BlockInfo,
  wanted: unknown,
  at = block.body.bottom + 1,
): Made {
  const { area, body, total, table, columns, native = area } = block;
  const { sheet, left, right } = area;
  const grid = gridOf(desk, sheet);
  const given = Array.isArray(wanted) ? wanted : wanted === undefined ? [] : [wanted];
  if (!given.length) refuse('rows is missing');
  const rows = given.every((one) => typeof one !== 'object' || one === null) ? [given] : given;
  const isLast = at > body.bottom;
  const [top, bottom] = [at, at + rows.length - 1];
  const own = writable(desk, { sheet, top, bottom, left, right });
  // Above a total row, or between others, there has to be room first.
  const room = roomFor(grid, own, total !== undefined || !isLast);
  const shifts: Shift[] = room ? [{ area: room, added: true, along: 'rows' }] : [];
  const formats: Step[] = [];
  const entries = rows.map((row, r): Entry[] => {
    const byName = Array.isArray(row) ? undefined : fieldsOf(row);
    if (Array.isArray(row) && row.length > columns.length)
      refuse(
        `a row has ${row.length} values, and the table has ${columns.length} columns: ${columns.map(({ name }) => name).join(', ')}`,
      );
    if (byName)
      for (const name of Object.keys(byName))
        if (columnNamed(block, name) === undefined) columnIn(desk, block, name);
    return columns.map((column, i) => {
      const value = Array.isArray(row)
        ? row[i]
        : Object.entries(byName!).find(([name]) => columnNamed(block, name) === column.column)?.[1];
      const cell = cellAt(sheet, top + r, column.column);
      if ((value === undefined || value === null) && column.formula && column.formula.count > 1) {
        const { text, row: from } = column.formula;
        const now = areaNow(cellAt(sheet, from, column.column), shifts)!.top;
        return shifted(adjusted(text, sheet, ...shifts), top + r - now, 0);
      }
      if (typeof value === 'string' && /^\s*[=＝]/.test(value))
        return around(rowFormula(desk, value, block, cell), sheet, shifts, own);
      const { entry, format } = entryOf(desk, value, cell, {
        kind: column.kind,
        format: grid.format(isLast ? body.bottom : at, column.column),
      });
      if (format) formats.push(numberStep(cell, format));
      return entry;
    });
  });
  // Their looks are those of the row before them, or of the one that was the first.
  const beside = isLast ? body.bottom : at > body.top ? at - 1 : bottom + 1;
  const last = { ...own, top: beside, bottom: beside };
  return {
    kind: 'rows',
    ...{ area: own, entries, at: own },
    steps: [
      ...(room ? [{ do: 'insert' as const, ...stepOn(room), move: 'down' as const }] : []),
      // Between its last row and a total of its own they are in the table by themselves.
      ...(table && isLast && native.bottom === body.bottom
        ? [
            {
              do: 'resizeTable' as const,
              sheet,
              name: table,
              range: addressOf({ ...native, bottom }, false),
            },
          ]
        : []),
      ...rows.map((_, r): Step => ({
        ...{
          do: 'likewise',
          ...stepOn({ ...own, top: top + r, bottom: top + r }),
          from: addressOf(last, false),
        },
      })),
      ...formats,
      { do: 'write', ...stepOn(own), cells: entries },
      ...(isLast || at === body.top ? longer(desk, block, own, shifts) : []),
      fit(own),
    ],
  };
}

/** The parts of a range that hold a table's rows: no header, no total. */
function bodiesIn(desk: Desk, area: Area): { block: BlockInfo; area: Area }[] {
  return (desk.read.blocks.get(area.sheet) ?? []).flatMap((block) => {
    if (!overlaps(block.body, area)) return [];
    const own = {
      ...area,
      top: Math.max(area.top, block.body.top),
      bottom: Math.min(area.bottom, block.body.bottom),
      left: Math.max(area.left, block.body.left),
      right: Math.min(area.right, block.body.right),
    };
    return [{ block, area: own }];
  });
}

export function clean(desk: Desk, op: Fields): Made {
  const area = writable(desk, areaIn(desk, op.range ?? op.table));
  const { sheet } = area;
  const grid = gridOf(desk, sheet);
  const given = [op.do ?? []].flat().map(String);
  const asked = given.filter((one) => TIDIES.includes(one as Tidy));
  // Cells with nothing in them get a value, or what stands above them.
  const fills = op.empty !== undefined && op.empty !== null && op.empty !== '';
  const fromAbove = /^(?:above|previous|上方|上面|上一行)$/i.test(String(op.empty));
  if (given.length && !asked.length && !fills)
    refuse(`do can be ${TIDIES.join(', ')}, and not “${given[0]}”. "empty" fills empty cells`);
  const map = new Map(Object.entries(fieldsOf(op.map)).map(([from, to]) => [plainly(from), to]));
  const all = !asked.length && !map.size && !fills;
  const code = formatOf(desk, op.format);
  const cells: CellChange[] = [];
  const unclear: Area[] = [];
  const styles: Step[] = [];
  for (const { block, area: own } of bodiesIn(desk, area))
    for (const info of block.columns) {
      const { column: number, kind } = info;
      if (number < own.left || number > own.right) continue;
      const texts: string[] = [];
      for (let row = own.top; row <= own.bottom; row++) {
        const value = grid.value(row, number);
        if (typeof value === 'string') texts.push(value);
      }
      const order = dateOrder(texts);
      // Of several columns each gets what is wrong in it. One alone is taken at its word.
      const isWrong = (one: Tidy) =>
        one === 'spaces' ||
        (one === 'number' ? info.numbersAsText : one === 'date' ? info.datesAsText : info.variants)
          .length > 0;
      const how: Tidy[] = all
        ? (['spaces', 'number', 'date'] as const).filter(isWrong)
        : (asked as Tidy[]).filter((one) => own.left === own.right || isWrong(one));
      // Of spellings that differ in spaces only, the one without counts for the others as well.
      const spaceless = (text: string) => text.replace(/\s/g, '');
      const spelled = new Map(
        info.variants.flatMap(({ to, from }) =>
          from.flatMap((one) =>
            all || (how.includes('spaces') && spaceless(one) === spaceless(to))
              ? [[all ? plainly(one) : one, to] as const]
              : [],
          ),
        ),
      );
      const dates: number[] = [];
      let above: Cell = null;
      for (let row = own.top; row <= own.bottom; row++) {
        const value = grid.value(row, number);
        const cell = cellAt(sheet, row, number);
        if (fills && grid.isEmpty(row, number) && !block.emptyRows.includes(row)) {
          const to = fromAbove ? above : entryValue(op.empty);
          if (to !== null) cells.push({ at: cell, from: null, to });
          continue;
        }
        above = value ?? above;
        if (value === null || grid.formula(row, number) || isError(value)) continue;
        const mapped =
          map.get(plainly(String(value))) ??
          (typeof value === 'string' ? spelled.get(all ? plainly(value) : value) : undefined);
        const {
          value: to,
          format,
          unclear: either,
        } = mapped === undefined
          ? tidied(value, how, order)
          : { value: entryValue(mapped), format: undefined, unclear: false };
        if (either) unclear.push(cell);
        if (
          typeof value === 'string' &&
          typeof to === 'number' &&
          how.includes('date') &&
          !format &&
          dateIn(value)
        )
          dates.push(row);
        else if (format && !code) styles.push(numberStep(cell, format));
        else if (typeof to === 'number' && typeof value === 'string' && !code)
          // In a cell for texts a number would be one, too.
          if (grid.format(row, number) === '@') styles.push(numberStep(cell, usualOf(info)));
        if (to !== value) cells.push({ at: cell, from: value, to });
      }
      const whole = { ...own, left: number, right: number };
      const usual = info.formats.find(([one]) => isDateFormat(one))?.[0];
      const several = info.formats.length > 1 && (kind === 'date' || kind === 'number');
      if (code && (kind !== 'text' || how.includes('date') || how.includes('number')))
        styles.push(numberStep(whole, code));
      else if (dates.length) styles.push(numberStep(whole, usual ?? 'yyyy-mm-dd'));
      else if (all && several) styles.push(numberStep(whole, info.formats[0][0]));
    }
  if (!cells.length && !styles.length) {
    if (unclear.length)
      refuse(
        `${unclear
          .map((one) => addressOf(one, false))
          .slice(0, 5)
          .join(', ')} could be read with the day or the month first. Ask the person which it is`,
      );
    // By its name the model sees when it is about another column than it thinks.
    const names = bodiesIn(desk, area).flatMap(({ block, area: own }) =>
      block.columns
        .filter(({ name, column }) => name && column >= own.left && column <= own.right)
        .map(({ name }) => name),
    );
    const which = names.length === 1 ? `, which is the column ${names[0]},` : '';
    needless(
      `all of ${addressOf(area)} was checked${which || ','} and there is nothing to tidy like that`,
    );
  }
  return {
    kind: 'clean',
    ...{ area, cells, unclear, at: area },
    ...(code && { format: code }),
    steps: [
      ...styles,
      ...writesOf(
        sheet,
        cells.map(({ at, to }) => ({ row: at.top, column: at.left, entry: kept(to) as Entry })),
      ),
    ],
  };
}
/** The number format of a column, but for texts. */
const usualOf = ({ formats }: BlockInfo['columns'][number]) =>
  formats.find(([one]) => one !== '@')?.[0] ?? 'General';
const entryValue = (given: unknown): Cell =>
  given === null || typeof given === 'number' || typeof given === 'boolean' ? given : String(given);

export function replace(desk: Desk, op: Fields): Made {
  const find = typeof op.find === 'string' && op.find !== '' ? op.find : refuse('find is missing');
  const to = op.with === undefined ? refuse('with is missing') : String(op.with ?? '');
  const everywhere = op.range === undefined || /^all$/i.test(String(op.range));
  const { read } = desk;
  const areas = everywhere
    ? [...read.grids.values()]
        .map(({ area }) => area)
        .filter(({ sheet }) => !read.info.sheets.find(({ name }) => name === sheet)?.locked)
    : [op.range].flat().map((range) => writable(desk, areaIn(desk, range)));
  const like = new RegExp(
    find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
    op.case === true ? 'g' : 'gi',
  );
  const cells: CellChange[] = [];
  /** Cells that have it, and something else as well. */
  const within: Area[] = [];
  /** How many say it that way already. */
  let same = 0;
  for (const area of areas) {
    const grid = gridOf(desk, area.sheet);
    for (
      let row = Math.max(area.top, grid.area.top);
      row <= Math.min(area.bottom, grid.area.bottom);
      row++
    )
      for (
        let column = Math.max(area.left, grid.area.left);
        column <= Math.min(area.right, grid.area.right);
        column++
      ) {
        const value = grid.value(row, column);
        if (
          value === null ||
          grid.formula(row, column) ||
          isError(value) ||
          typeof value === 'boolean'
        )
          continue;
        const text = String(value);
        const whole = text.trim().toLowerCase() === find.trim().toLowerCase();
        like.lastIndex = 0;
        const has = typeof value === 'number' ? whole : like.test(text);
        if (has && !whole) within.push(cellAt(area.sheet, row, column));
        if (!has || (op.whole === true && !whole)) continue;
        like.lastIndex = 0;
        const next = whole ? to : text.replace(like, () => to);
        like.lastIndex = 0;
        if (next === text) same++;
        else cells.push({ at: cellAt(area.sheet, row, column), from: value, to: next });
      }
  }
  if (!cells.length && (same || find === to)) needless(`it says “${to}” already`);
  if (!cells.length && within.length) {
    const [first] = within;
    refuse(
      `no cell has only “${find}” in it, but ${within.length} have it in their text, such as ${addressOf(first, false)} “${String(gridOf(desk, first.sheet).value(first.top, first.left))}”. Leave out whole to replace it there`,
    );
  }
  if (!cells.length) {
    // A model may look for it in the column beside.
    const where = [...read.blocks.values()].flat().flatMap(({ body, columns }) =>
      columns.flatMap(({ column, name }) => {
        const grid = gridOf(desk, body.sheet);
        const own = { ...body, left: column, right: column };
        const all = Array.from({ length: rowsOf(body) }, (_, i) =>
          grid.value(body.top + i, column),
        );
        const count = all.filter(
          (value) => typeof value === 'string' && value.toLowerCase().includes(find.toLowerCase()),
        ).length;
        const cellsThere = `${count} cell${count > 1 ? 's' : ''}`;
        return count ? [`${addressOf(own)}${name ? ` (${name})` : ''}, ${cellsThere}`] : [];
      }),
    );
    refuse(
      `“${find}” isn’t in ${everywhere ? 'any cell' : areas.map((area) => addressOf(area)).join(', ')}${where.length ? `, but in ${where.slice(0, 3).join(' and in ')}` : ''}. Formulas aren’t searched`,
    );
  }
  const sheets = [...new Set(cells.map(({ at }) => at.sheet))];
  return {
    kind: 'replace',
    ...{
      areas: areas.filter(({ sheet }) => sheets.includes(sheet)),
      cells,
      find,
      with: to,
      at: cells[0].at,
    },
    steps: sheets.flatMap((sheet) =>
      writesOf(
        sheet,
        cells
          .filter(({ at }) => at.sheet === sheet)
          .map(({ at, from, to: next }) => ({
            ...{ row: at.top, column: at.left },
            entry:
              typeof from === 'number' && numberIn(String(next))
                ? numberIn(String(next))!.value
                : next === ''
                  ? ''
                  : kept(next as Entry),
          })),
      ),
    ),
  };
}

/**
 * To how many decimals amounts are kept: at least cents. Rates and shares are too small for that,
 * and stay as exact as they come out.
 */
function decimalsIn(grid: Grid, area: Area): number | undefined {
  let most = 2;
  for (let row = area.top; row <= Math.min(area.bottom, grid.area.bottom); row++)
    for (let column = area.left; column <= Math.min(area.right, grid.area.right); column++) {
      const value = grid.value(row, column);
      if (typeof value !== 'number' || grid.formula(row, column)) continue;
      if (value !== 0 && Math.abs(value) < 1) return undefined;
      most = Math.max(most, /\.(\d+)$/.exec(String(value))?.[1].length ?? 0);
    }
  return most > 6 ? undefined : most;
}

export function compute(desk: Desk, op: Fields): Made {
  const area = writable(desk, areaIn(desk, op.range));
  const grid = gridOf(desk, area.sheet);
  const amount = (name: string) => {
    const given = op[name];
    if (given === undefined || given === null) return undefined;
    const value = typeof given === 'number' ? given : numberIn(String(given))?.value;
    return value === undefined || !Number.isFinite(value)
      ? refuse(`${name} has to be a number`)
      : value;
  };
  const what: Calculation = {
    times: amount('times'),
    plus: amount('plus'),
    round: amount('round'),
  };
  if (Object.values(what).every((one) => one === undefined))
    refuse('it needs times, plus or round');
  what.round ??= decimalsIn(grid, area);
  const cells: CellChange[] = [];
  let formulas = 0;
  for (
    let row = Math.max(area.top, grid.area.top);
    row <= Math.min(area.bottom, grid.area.bottom);
    row++
  )
    for (
      let column = Math.max(area.left, grid.area.left);
      column <= Math.min(area.right, grid.area.right);
      column++
    ) {
      const value = grid.value(row, column);
      if (grid.formula(row, column)) formulas++;
      if (typeof value !== 'number' || grid.formula(row, column)) continue;
      const next = value * (what.times ?? 1) + (what.plus ?? 0);
      const factor = 10 ** (what.round ?? 10);
      const to = Number(
        (
          (Math.sign(next) * Math.round(Number((Math.abs(next) * factor).toPrecision(15)))) /
          factor
        ).toPrecision(15),
      );
      if (to !== value) cells.push({ at: cellAt(area.sheet, row, column), from: value, to });
    }
  if (!cells.length)
    refuse(
      formulas
        ? `${addressOf(area)} holds formulas, which follow the cells they refer to. Change those, or the formula with set`
        : `there are no numbers in ${addressOf(area)} that this would change`,
    );
  return {
    kind: 'compute',
    ...{ area, cells, what, at: area },
    steps: writesOf(
      area.sheet,
      cells.map(({ at, to }) => ({ row: at.top, column: at.left, entry: to })),
    ),
  };
}
/** Whether a column's formulas take something from the rows above or below, as a running total does. */
export const looksAround = (block: BlockInfo): BlockInfo['columns'] =>
  block.columns.filter(
    ({ formula, column }) =>
      formula &&
      formula.count > 1 &&
      /R\[-?[1-9]\d*\]/.test(relativeTo(formula.text, formula.row, column)),
  );
