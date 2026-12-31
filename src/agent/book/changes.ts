import type { BlockInfo } from '../../workbook/profile';
import { asDollars, isoOf } from '../../workbook/numbers';
import { isSameLabel, plainly as plainLabel } from '../../workbook/labels';
import { columnNamed, plainWhere } from '../../workbook/query';
import {
  addressOf,
  areaNow,
  cellAt,
  columnName,
  columnsOf,
  contains,
  MOST_COLUMNS,
  MOST_ROWS,
  overlaps,
  parseArea,
  rowsOf,
  sheetPrefix,
  type Area,
  type Shift,
} from '../../workbook/refs';
import type { Cell, ChartSpec, ChartType, Entry, Look, Rule, Step } from '../../workbook/types';
import { Draft } from './draft';
import { literalOf } from './formula';
import * as cells from './ops-cells';
import * as joined from './ops-joined';
import * as looks from './ops-looks';
import * as made from './ops-made';
import * as rows from './ops-rows';
import { givenAsTotal, total } from './ops-total';
import { previewOf, probesOf, type Preview } from './preview';
import { blockAt, selectedAreas, sheetNamed, type BookRead } from './read';

// What the model asks to have done to the workbook, checked one by one against the cells as they
// were read. The reasons are for the model, which gets them back to correct itself.

/** A cell that changes: what is in it, and what will be. */
export interface CellChange {
  at: Area;
  from: Cell;
  to: Cell;
}
/** What of the names in a column isn't in the table it was looked up in, or has several rows. */
export interface Found {
  from: string;
  missing: string[];
  several: string[];
  /** What cells show for one that is missing. */
  none: string;
}
/** A label of a column that becomes another one that is there as well, and in how many cells. */
export interface Merged {
  from: string;
  to: string;
  column: string;
  count: number;
}
export type BookChange = {
  id: string;
  /** Which operation of the answer it is, counted from 0, and others that went into it. */
  op: number;
  also?: number[];
  /** What is done, a step at a time, each with the places that cells have by then. */
  steps: Step[];
  /** The cells it is about, as they are called once all changes are made. */
  at?: Area;
  preview?: Preview;
  /** Two labels that say different things, such as North and South, become one. */
  merged?: Merged[];
  /** What was looked up in another table: what it doesn’t have, and what it has several of. */
  found?: Found;
} & (
  | {
      kind: 'set';
      area: Area;
      entries: Entry[][];
      formula?: string;
      /** Formulas that it writes something else over, and other contents. */
      lost?: number;
      over?: number;
      /** Cells that the person has written into in the meantime, and that stay. */
      kept?: number;
    }
  | { kind: 'column'; area: Area; name: string; formula?: string; inserted: boolean }
  /** Rows added at the end of a block, or put between others. */
  | { kind: 'rows'; area: Area; entries: Entry[][] }
  /** Figures below a table, and the columns they are of. */
  | { kind: 'total'; area: Area; entries: Entry[][]; of: string[] }
  | { kind: 'clean'; area: Area; cells: CellChange[]; unclear: Area[]; format?: string }
  | { kind: 'replace'; areas: Area[]; cells: CellChange[]; find: string; with: string }
  | { kind: 'compute'; area: Area; cells: CellChange[]; what: Calculation }
  | { kind: 'sort'; area: Area; by: { name: string; down: boolean }[] }
  | {
      kind: 'delete';
      what: 'rows' | 'columns' | 'repeated' | 'empty';
      sheet: string;
      areas: Area[];
      words?: string;
    }
  | { kind: 'insert'; area: Area }
  | { kind: 'format'; areas: Area[]; look: Look; width?: 'fit' | number; like?: Area }
  /** With the format of its cells, where the limits of the rule are shares or dates. */
  | {
      kind: 'highlight';
      area: Area;
      rule: Rule;
      code?: string;
      /** It colors nothing now, though it would in the column beside. */
      none?: string;
    }
  | { kind: 'options'; area: Area; list: string[] }
  | { kind: 'table'; area: Area; name?: string }
  | {
      kind: 'view';
      sheet: string;
      frozen?: { rows: number; columns: number };
      filter?: Area | null;
      /** Which rows the filter leaves, for the model, and how many that are. */
      where?: string;
      rows?: number;
    }
  | {
      kind: 'summary';
      from: Area;
      /** Other tables with a column of their own in it. */
      others?: Area[];
      by: string[];
      show: string[];
      area: Area;
      onNew?: string;
      groups: number;
    }
  | { kind: 'chart'; sheet: string; chart: ChartSpec }
  /** Another kind or title for a chart that is there. */
  | {
      kind: 'rechart';
      sheet: string;
      name: string;
      type?: ChartType;
      title?: string;
      /** The title that is seen until then. */
      called: string;
    }
  | { kind: 'unchart'; sheet: string; name: string; called: string }
  /** With `copied`, its rows are those of other tables. */
  | { kind: 'sheet'; name: string; area: Area; entries: Entry[][]; copied?: boolean }
  | { kind: 'rename'; from: string; to: string }
  | { kind: 'drop'; name: string }
  /**
   * What so many requests before this one changed is taken back, and what they took back themselves
   * comes again. With `bare` it doesn't: something else is made in its place.
   */
  | { kind: 'undo'; requests: number; bare?: boolean }
);
export interface Calculation {
  times?: number;
  plus?: number;
  round?: number;
  /** Anything else, as the formula of the first cell, which is about what is in it. */
  formula?: string;
}

/** What this connection to Excel can do. Everything else every one of them can. */
export interface BookAbilities {
  /** Something that was changed in this conversation can be taken back. */
  undo?: boolean;
}
export interface Resolved {
  /** In the order they are made. */
  changes: BookChange[];
  /** What can't be made: its place in the list, its op and why. */
  refused: string[];
  /** What is like that already, and why. */
  needless: string[];
  /** Changes to more than the selected cells, when a request is only about those. */
  beyond: BookChange[];
  /** The workbook they are made on, and as it will be, as far as that can be told here. */
  before: BookRead;
  after: BookRead;
  /** What will have come and gone by then. */
  shifts: Shift[];
}

export type Fields = Record<string, unknown>;
export const fieldsOf = (value: unknown): Fields =>
  typeof value === 'object' && value !== null && !Array.isArray(value) ? (value as Fields) : {};

/** One request's changes while they are worked out. */
export interface Desk {
  /** The workbook with the changes that are worked out already. */
  read: BookRead;
  /** What has come and gone since the model saw it. */
  shifts: Shift[];
  /** What stands before amounts of money here. */
  currency: string;
  /** Cells that the person has written into since the model saw the workbook. */
  keep: Area[];
  /** What was changed before can be taken back. */
  undo?: boolean;
}
/** A change before it has its number. */
export type Made = BookChange extends infer One
  ? One extends BookChange
    ? Omit<One, 'id' | 'op' | 'preview'>
    : never
  : never;

/** Why something can't be done, for the model. */
export const refuse = (why: string): never => {
  throw new Refusal(why);
};
/** Why there is nothing to do: it is like that already. */
export const needless = (why: string): never => {
  throw Object.assign(new Refusal(why), { needless: true });
};
export class Refusal extends Error {
  needless = false;
}

/** Why nothing is done with rows that meet a condition: there are none, and this is what there is. */
export function noneLike(
  { read }: Desk,
  block: BlockInfo,
  where: unknown,
  /** It would do without a condition as well. */
  { optional = false } = {},
): never {
  // A model may look for a value in the wrong column, or on the wrong sheet.
  const plain = (one: unknown) => String(one).normalize('NFKC').trim().toLowerCase();
  const elsewhere = plainWhere(where).flatMap(({ column, is }) => {
    const wanted = [is ?? []].flat().filter((one) => typeof one === 'string' && one.trim());
    return wanted.flatMap((one) => {
      for (const other of [block, ...[...read.blocks.values()].flat()])
        for (const own of other.columns) {
          if (other === block && own.column === columnNamed(block, column)) continue;
          if (
            own.values.some(([value]) => typeof value === 'string' && plain(value) === plain(one))
          )
            return [`“${String(one)}” is in the column ${own.name} of ${addressOf(other.area)}`];
        }
      return [];
    });
  });
  const about = new Set(plainWhere(where).map(({ column }) => columnNamed(block, column)));
  const there = block.columns.flatMap(({ column, name, kind, min, max, values, distinct }) => {
    if (!about.has(column)) return [];
    if (min !== undefined && max !== undefined) {
      const [from, to] = kind === 'date' ? [min, max].map(isoOf) : [min, max];
      return [`${name} goes from ${from} to ${to}`];
    }
    const some = values.slice(0, 6).map(([one]) => String(one));
    return some.length ? [`${name} is ${some.join(', ')}${distinct > 6 ? ' and others' : ''}`] : [];
  });
  return refuse(
    `no row of ${addressOf(block.area)} is like that${there.length ? `: ${there.join('; ')}` : ''}. ${elsewhere.length ? elsewhere.join('. ') : optional ? 'If all rows are meant, leave where out. If only such rows are, say so, and leave changes empty' : 'Say so, and leave changes empty'}`,
  );
}

const OF_TABLE = /^([\p{L}_][\p{L}\p{N}_.]*)(?:\[\[?([^\]]+)\]?\])?$/u;
/**
 * The cells that the model means, where they are by now: an address as the workbook was shown, a
 * sheet's name, the name of a table or of a column. Whole columns and rows end where their
 * contents do.
 */
export function areaIn({ read, shifts }: Desk, given: unknown, needed = 'range'): Area {
  if (typeof given !== 'string' || !given.trim()) return refuse(`${needed} is missing`);
  const { info } = read;
  const text = given.trim();
  const found = parseArea(text, info.active);
  if (found) {
    // With the name of a native table its sheet is meant.
    const sheet =
      sheetNamed(info, found.sheet) ??
      info.sheets.find(({ tables }) =>
        tables.some(({ name }) => name.toLowerCase() === found.sheet.toLowerCase()),
      );
    if (!sheet)
      return refuse(`there is no sheet “${found.sheet}”. The sheets are ${sheetsOf(read)}`);
    const area =
      areaNow({ ...found, sheet: sheet.name }, shifts) ??
      refuse(`${text} is gone by then: another change of this answer deletes it`);
    const whole = parseArea(sheet.used ?? 'A1', sheet.name)!;
    const { bottom, right } = area;
    return {
      ...area,
      bottom: bottom === MOST_ROWS ? Math.max(area.top, whole.bottom) : bottom,
      right: right === MOST_COLUMNS ? Math.max(area.left, whole.right) : right,
      ...(bottom === MOST_ROWS && area.top === 1 && { top: whole.top }),
      ...(right === MOST_COLUMNS && area.left === 1 && { left: whole.left }),
    };
  }
  // Sales[Revenue] is a column of a native table, or else of the table on the sheet Sales.
  const [, before, inside] = /^([^[\]!]+)\[\[?([^[\]]+)\]?\]$/.exec(text) ?? [];
  const isSheet =
    inside !== undefined &&
    sheetNamed(info, before.replace(/^'|'$/g, '')) !== undefined &&
    !info.sheets.some(({ tables }) =>
      tables.some((one) => one.name.toLowerCase() === before.toLowerCase()),
    );
  const [onSheet, name] = isSheet
    ? [before, inside]
    : text.includes('!')
      ? [text.slice(0, text.lastIndexOf('!')), text.slice(text.lastIndexOf('!') + 1)]
      : [undefined, text];
  const sheet = sheetNamed(info, (onSheet ?? text).replace(/^'|'$/g, ''));
  if (sheet && !onSheet) {
    const blocks = read.blocks.get(sheet.name) ?? [];
    if (!blocks.length) return refuse(`the sheet “${sheet.name}” is empty`);
    return [...blocks].sort((a, b) => size(b) - size(a))[0].area;
  }
  const [, table, column] = OF_TABLE.exec(name) ?? [];
  for (const [own, blocks] of read.blocks)
    for (const block of blocks) {
      if (sheet && own !== sheet.name) continue;
      if (table && block.table?.toLowerCase() === table.toLowerCase()) {
        if (!column) return block.area;
        const number = columnNamed(block, column.replace(/^@/, ''));
        if (number) return { ...block.body, left: number, right: number };
      }
    }
  const near = [...read.blocks.entries()]
    .filter(([own]) => own === (sheet?.name ?? info.active))
    .flatMap(([, blocks]) => blocks);
  for (const block of near) {
    const number = block.columns.find(
      (one) => one.name.trim().toLowerCase() === name.trim().toLowerCase(),
    )?.column;
    if (number) return { ...block.body, left: number, right: number };
  }
  return refuse(
    `“${text}” is no range. Write it like ${addressOf({ sheet: info.active, top: 2, left: 2, bottom: 9, right: 3 })}`,
  );
}
const size = ({ area }: BlockInfo) => rowsOf(area) * columnsOf(area);
const sheetsOf = ({ info }: BookRead) => info.sheets.map(({ name }) => `“${name}”`).join(', ');

/** The block that something is about: the one an address is on, or the one that is selected. */
export function blockIn(desk: Desk, given: unknown): BlockInfo {
  const { read } = desk;
  if (given === undefined || given === null) {
    const [selected] = selectedAreas(read);
    const own = selected && blockAt(read, selected);
    if (own) return own;
    const blocks = read.blocks.get(read.info.active) ?? [];
    if (blocks.length) return [...blocks].sort((a, b) => size(b) - size(a))[0];
    return refuse('range is missing: say which table is meant');
  }
  const area = areaIn(desk, given, 'range');
  return blockAt(read, area) ?? refuse(`there is nothing in ${addressOf(area)}`);
}
/** The number of a column in a block, by its name, its letter or an address in it. */
export function columnIn(desk: Desk, block: BlockInfo, given: unknown): number {
  const words = typeof given === 'string' ? given.trim() : '';
  const named = block.columns.find(
    ({ name }) => name && name.trim().toLowerCase() === words.toLowerCase(),
  );
  if (named) return named.column;
  // A letter, or the cells of the column, as they were shown.
  const { sheet } = block.area;
  const letter = /^(?:column\s+)?\$?([a-z]{1,3})$/i.exec(words)?.[1];
  const area = parseArea(letter ? `${letter}:${letter}` : words, sheet);
  const now = area && areaNow(area, desk.shifts);
  if (now && now.left === now.right && overlaps({ ...now, top: 1, bottom: MOST_ROWS }, block.area))
    return now.left;
  const own = letter && desk.shifts.length ? undefined : columnNamed(block, given);
  return own ?? noColumn(desk, block, String(given));
}
/** Why a column can’t be meant, with those that there are and the table that has it. */
export function noColumn({ read }: Desk, block: BlockInfo, given: string): never {
  const same = (name: string) => name.trim().toLowerCase() === given.trim().toLowerCase();
  const others = [...read.blocks.values()]
    .flat()
    .filter((one) => one !== block && one.columns.some(({ name }) => same(name)))
    .slice(0, 3)
    .map(({ area }) => addressOf(area));
  return refuse(
    `there is no column “${given}” in ${addressOf(block.area)}. Its columns are ${block.columns.map(({ name, column }) => name || columnName(column)).join(', ')}${others.length ? `. ${others.join(' and ')} ${others.length > 1 ? 'have' : 'has'} one` : ''}`,
  );
}
/** Cells that can be written to: on a sheet that isn't protected, and not in a pivot table. */
export function writable({ read }: Desk, area: Area): Area {
  const sheet = read.info.sheets.find(({ name }) => name === area.sheet);
  if (sheet?.locked)
    return refuse(
      `the sheet “${area.sheet}” is protected. Only the person can take that off, under Review > Unprotect Sheet`,
    );
  for (const range of sheet?.pivots ?? [])
    if (overlaps(parseArea(range, area.sheet)!, area))
      return refuse(`${addressOf(area)} is in a pivot table, whose cells can’t be changed`);
  return area;
}
export const stepOn = (area: Area) => ({ sheet: area.sheet, range: addressOf(area, false) });

type Operation = (desk: Desk, op: Fields) => Made | Made[];
const OPERATIONS: Record<string, Operation> = {
  set: (desk, op) => givenAsTotal(desk, op) ?? cells.inPlace(desk, op) ?? cells.set(desk, op),
  column: cells.column,
  append: (desk, op) => givenAsTotal(desk, op) ?? cells.append(desk, op),
  total,
  clean: cells.clean,
  replace: cells.replace,
  compute: cells.compute,
  sort: rows.sort,
  dedupe: rows.dedupe,
  delete: rows.remove,
  insert: rows.insert,
  format: looks.format,
  highlight: looks.highlight,
  options: looks.options,
  table: looks.table,
  view: looks.view,
  summarize: (desk, op) => made.withChart(joined.summarize(desk, op), desk, op),
  chart: made.chart,
  sheet: (desk, op) => made.withChart(made.sheet(desk, op), desk, op),
  copy: (desk, op) => made.withChart(joined.copy(desk, op), desk, op),
  lookup: joined.lookup,
  rename: made.rename,
};
/** What is done first: cells in their places, then rows that come and go, and what is made of it. */
const RANK: Record<string, number> = {
  ...{
    set: 1,
    column: 1,
    lookup: 1,
    clean: 1,
    replace: 1,
    compute: 1,
    format: 1,
    highlight: 1,
    options: 1,
  },
  ...{ delete: 2, insert: 2, append: 2, dedupe: 2, sort: 3, total: 3.5, table: 4, sheet: 5 },
  ...{ summarize: 5, copy: 5, chart: 6, view: 7, rename: 8 },
};
interface Asked {
  op: Fields;
  /** Its place in the answer, and those of others that go with it. */
  i: number;
  also?: number[];
  rank: number;
}
/** All the operations that changes came from. */
export const operationsIn = (changes: BookChange[]): Set<number> =>
  new Set(changes.flatMap(({ op, also = [] }) => [op, ...also]));
/** Rows such as Sales!3:5, or columns such as C:C. */
const ROWS = /^(?:.*!)?\$?\d+:\$?\d+$/;
const COLUMNS = /^(?:.*!)?\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$/i;
/** Operations whose sheet is what they are about. */
const OF_SHEETS = ['sheet', 'rename', 'view', 'chart', 'undo'];
/** Fields that name cells or a table. */
const PLACES = ['range', 'cell', 'table', 'data', 'from', 'like'];
/** An operation that has its sheet beside the cells, with the sheet in what it calls them. */
function onSheet(op: Fields, { info }: BookRead): Fields {
  const sheet = typeof op.sheet === 'string' ? sheetNamed(info, op.sheet)?.name : undefined;
  if (!sheet || OF_SHEETS.includes(String(op.op))) return op;
  const isKnown = (name: string) =>
    name.includes('!') ||
    sheetNamed(info, name) !== undefined ||
    info.sheets.some(({ tables }) =>
      tables.some((one) => one.name.toLowerCase() === name.trim().toLowerCase()),
    );
  const there = (given: unknown): unknown =>
    Array.isArray(given)
      ? given.map(there)
      : typeof given !== 'string' || isKnown(given)
        ? given
        : /^all$/i.test(given.trim())
          ? sheet
          : sheetPrefix(sheet) + given.trim();
  const named = PLACES.filter((place) => op[place] !== undefined && op[place] !== null);
  const isDelete = op.op === 'delete' && !['rows', 'columns', 'where'].some((one) => op[one]);
  return {
    ...op,
    ...Object.fromEntries(named.map((place) => [place, there(op[place])])),
    ...(!named.some((place) => place !== 'like') && !isDelete && { range: sheet }),
  };
}
/** A formula for a share that is shown in percent, without the 100 that its format stands for. */
const asShare = (formula: string) =>
  formula
    // What is rounded to a tenth of a percent has three decimals.
    .replace(/\s*\*\s*100\s*,\s*(\d)\s*\)/, (_, digits: string) => `,${Number(digits) + 2})`)
    .replace(/\s*\*\s*100(?![\d.%])/, '')
    .replace(/(^\s*[=＝]|[(,])\s*100\s*\*\s*/, '$1');
/** What is written into cells or into a new column, in the plain way to say it. */
function writtenPlainly(op: Fields): Fields {
  const { formula, value, values, format, ...others } = op;
  const isThere = (one: unknown) => one !== undefined && one !== null;
  // Nothing to write but a format is one.
  if (op.op === 'set' && isThere(format) && ![formula, value, values].some(isThere))
    return { op: 'format', range: op.range ?? op.cell, number: format };
  // “position”: “after”, “column”: “Units” for a new column of another name.
  if (op.op === 'column' && isThere(op.position) && isThere(op.name)) {
    const { position, column, of, ...rest } = op;
    const [, side, name] = /^\s*(before|after)\b\s*(.*)$/i.exec(String(position)) ?? [];
    const beside = name || (column ?? of);
    const place = side && beside ? { [side.toLowerCase()]: beside } : { at: position };
    return writtenPlainly({ ...place, ...rest });
  }
  if (typeof formula !== 'string') return op;
  // ="North" is a text, and no formula has to stand in the cell for it.
  const literal = literalOf(formula);
  if (literal !== undefined) return { ...others, format, value: literal };
  const isShare = formula.includes('/') && /%|^percent/i.test(String(format ?? ''));
  return isShare ? { ...op, formula: asShare(formula) } : op;
}
/**
 * An operation under the names that it has here: a table with rows of its own is a new sheet, and
 * rows to be put in have their place and their values.
 */
function plainly(given: Fields): Fields {
  const { from, in: within, on, ...others } = given;
  // “from”, “in” or “on” for the table, where that isn’t what they are for.
  const table = from ?? within ?? on;
  const isNamed = ['table', 'range', 'cell', 'data', 'sheet'].some(
    (one) => given[one] !== undefined,
  );
  const hasOwn = ['summarize', 'copy', 'lookup', 'chart', 'rename', 'view'];
  const op =
    typeof table === 'string' && !isNamed && !hasOwn.includes(String(given.op))
      ? { ...others, table }
      : given;
  if (op.op === 'set' || op.op === 'column') return writtenPlainly(op);
  if (op.op === 'table' && (op.rows !== undefined || op.headers !== undefined))
    return { ...op, op: 'sheet', name: op.name ?? op.to ?? op.sheet };
  if (op.op === 'delete') {
    // A column or a row alone. With a condition beside it, it is no name of what goes.
    const { column, row, ...rest } = op;
    const others = Object.keys(rest).some(
      (one) => !['op', 'sheet', 'table', 'range'].includes(one),
    );
    if (others || (column === undefined) === (row === undefined)) return op;
    return { ...rest, ...(column === undefined ? { rows: row } : { columns: column }) };
  }
  if (op.op !== 'insert' || op.columns !== undefined) return op;
  const { rows, range, row, before, after, at = before ?? row, ...rest } = op;
  const isValues = [rows].flat().some((one) => typeof one === 'object' && one !== null);
  if (rows !== undefined && !isValues) return op;
  const values = isValues ? rows : op.values;
  const text = String(range ?? '');
  const next = Number(after) + 1;
  const place = Number(at) ? at : next ? next : ROWS.test(text) ? text : undefined;
  if (place !== undefined) return { ...rest, op: 'insert', rows: place, values };
  if (COLUMNS.test(text)) return { ...rest, columns: text };
  return isValues ? { ...rest, op: 'append', table: op.table ?? range, rows: values } : op;
}
/** The operations in the order they are made. */
function arranged(given: unknown[], read: BookRead): Asked[] {
  const { info } = read;
  const asked = given.flatMap((one, i): Asked[] => {
    // What is left out keeps its place, so that the others keep theirs.
    if (one === undefined || one === null) return [];
    const op = onSheet(plainly(fieldsOf(one)), read);
    const name = String(op.op ?? '');
    const lines = op.rows ?? op.columns ?? op.where;
    const drops = name === 'delete' && lines === undefined && op.range === undefined;
    return [{ op, i, rank: drops ? 9 : (RANK[name] ?? 0) }];
  });
  // When the others call a sheet by its new name, it gets that first.
  const saying = (one: Asked) => JSON.stringify(one.op).toLowerCase();
  for (const one of asked) {
    if (one.op.op !== 'rename') continue;
    const [from, to] = [one.op.sheet ?? one.op.from, one.op.name ?? one.op.to].map((name) =>
      String(name ?? '').toLowerCase(),
    );
    const others = asked.filter((other) => other !== one).map(saying);
    const name = (words: string, own: string) => own !== '' && words.includes(own);
    if (others.some((words) => name(words, to)) && !others.some((words) => name(words, from)))
      one.rank = 0;
  }
  // An empty column that is put in for one that comes anyway: that makes its own room there.
  const taken = new Set<Asked>();
  const rooms = asked.filter(({ op, i }) => {
    if (op.op !== 'insert' || op.columns === undefined || op.values !== undefined) return false;
    const room = linesOf(op, info.active);
    if (!room || room.left !== room.right) return false;
    const own = asked.find((one) => {
      const about = String(one.op.table ?? one.op.range ?? one.op.beside ?? '');
      const sheet =
        parseArea(about, info.active)?.sheet ?? (sheetNamed(info, about)?.name || undefined);
      const table = info.sheets.find(({ tables }) =>
        tables.some(({ name }) => name.toLowerCase() === about.toLowerCase()),
      );
      return (
        one.op.op === 'column' &&
        !taken.has(one) &&
        (sheet ?? table?.name ?? info.active).toLowerCase() === room.sheet.toLowerCase()
      );
    });
    if (!own) return false;
    taken.add(own);
    const isPlaced = [own.op.before, own.op.after, own.op.at].some((one) => one !== undefined);
    const isWithin = (read.blocks.get(room.sheet) ?? []).some(
      ({ area }) => room.left >= area.left && room.left <= area.right,
    );
    if (!isPlaced && isWithin) own.op = { ...own.op, before: columnName(room.left) };
    own.also = [...(own.also ?? []), i];
    return true;
  });
  // A sheet that is made twice is one: a summary says more than the same written out.
  const makes = ({ op, rank }: Asked) =>
    rank === 5
      ? String((op.op === 'sheet' ? op.name : op.to) ?? '')
          .trim()
          .toLowerCase()
      : '';
  const isTwice = (one: Asked) =>
    makes(one) !== '' &&
    one.op.op === 'sheet' &&
    asked.some((other) => other.op.op !== 'sheet' && makes(other) === makes(one));
  // The same made of several tables, for one sheet, is made of all of them at once.
  const joined = asked.filter((one) => {
    const { op, i } = one;
    if (makes(one) === '' || op.op === 'sheet') return false;
    const partOf = ({ op: own }: Asked) =>
      JSON.stringify([own.op, own.by, own.show, own.columns, own.sort, own.first]);
    const first = asked.find(
      (other) => other.i < i && makes(other) === makes(one) && partOf(other) === partOf(one),
    );
    const sourceOf = ({ from, range, table, where }: Fields) => ({
      from: from ?? range ?? table,
      where,
    });
    if (!first) return false;
    const all = Array.isArray(first.op.from) ? (first.op.from as unknown[]) : [sourceOf(first.op)];
    const name = (source: unknown) => JSON.stringify(fieldsOf(source).from ?? source);
    if (all.some((source) => name(source) === name(sourceOf(op)))) return false;
    first.op = { ...first.op, from: [...all, sourceOf(op)], where: undefined };
    first.also = [...(first.also ?? []), i];
    return true;
  });
  // Values for rows that this answer puts in go with them.
  const own = asked.filter((one) => {
    if (isTwice(one) || rooms.includes(one) || joined.includes(one)) return false;
    if (one.op.op !== 'set') return true;
    const area = parseArea(String(one.op.range ?? one.op.cell ?? ''), info.active);
    const rows = asked.find(({ op, i }) => {
      if (op.op !== 'insert' || i > one.i || !area) return false;
      const lines = linesOf(op, info.active);
      return lines && contains({ ...lines, sheet: area.sheet }, area) && lines.sheet === area.sheet;
    });
    if (!rows) return true;
    rows.op = { ...rows.op, sets: [...((rows.op.sets as Fields[]) ?? []), one.op] };
    rows.also = [...(rows.also ?? []), one.i];
    return false;
  });
  // What is about a sheet that is made here comes after it, and one that others refer to first.
  const news = own.filter(({ rank }) => rank === 5);
  const nameOf = ({ op }: Asked) => String(op.op === 'sheet' ? op.name : (op.to ?? op.name ?? ''));
  const needs = (one: Asked, other: Asked) => {
    const name = nameOf(other).toLowerCase();
    const words = JSON.stringify(one.op).toLowerCase();
    return (
      one !== other &&
      name !== '' &&
      (words.includes(`${name}!`) ||
        words.includes(`${name.replace(/'/g, "''")}'!`) ||
        [one.op.sheet, one.op.range, one.op.data, one.op.from, one.op.table].some(
          (field) => typeof field === 'string' && field.toLowerCase() === name,
        ))
    );
  };
  // The same with a native table that gets a name of its own.
  const isThere = (name: string) =>
    sheetNamed(info, name) !== undefined ||
    info.sheets.some(({ tables }) =>
      tables.some((one) => one.name.toLowerCase() === name.toLowerCase()),
    );
  const tables = own.filter((one) => one.rank === 4 && !isThere(nameOf(one)));
  for (const one of own) {
    if (one.rank < 4 && tables.some((other) => needs(one, other))) one.rank = 4.5;
    if (one.rank < 5 && news.some((other) => needs(one, other))) one.rank = 5.5;
  }
  const sorted: Asked[] = [];
  const add = (one: Asked, under: Asked[] = []) => {
    if (sorted.includes(one) || under.includes(one)) return;
    for (const other of news) if (needs(one, other)) add(other, [...under, one]);
    sorted.push(one);
  };
  news.forEach((one) => add(one));
  const before = own.filter(({ rank }) => rank < 5).sort((a, b) => a.rank - b.rank || a.i - b.i);
  const after = own.filter(({ rank }) => rank > 5).sort((a, b) => a.rank - b.rank || a.i - b.i);
  return [...before, ...sorted, ...after];
}
/** The rows or columns that an operation puts in, as they are called afterwards. */
export function linesOf(op: Fields, active: string): Area | undefined {
  const given = op.rows ?? op.columns;
  const text = typeof given === 'number' ? `${given}:${given}` : String(given ?? '');
  const whole = /:/.test(text) ? text : text.replace(/(\$?[A-Z]+|\d+)$/i, '$1:$1');
  const sheet = op.sheet === undefined || /!/.test(whole) ? '' : sheetPrefix(String(op.sheet));
  const area = parseArea(sheet + whole, active);
  if (!area) return undefined;
  return op.rows === undefined
    ? { ...area, top: 1, bottom: MOST_ROWS }
    : { ...area, left: 1, right: MOST_COLUMNS };
}

/**
 * What puts entries right that were written into cells for texts. There Excel keeps a formula itself
 * as a text, without a word, and the sign that keeps 012 a text elsewhere would show. A formula
 * gets a plain format first.
 */
function writtenAgain(steps: Step[], { grids }: BookRead): Step[] {
  const runs: { at: Area; entries: Entry[]; isFormula: boolean }[] = [];
  for (const step of steps) {
    const area = step.do === 'write' ? parseArea(step.range, step.sheet) : undefined;
    const grid = grids.get(area?.sheet ?? '');
    if (step.do !== 'write' || !area || !grid) continue;
    for (let column = area.left; column <= area.right; column++)
      for (let row = area.top; row <= area.bottom; row++) {
        const entry = step.cells[row - area.top]?.[column - area.left];
        // As it was written it is there: elsewhere it is worked out, or has lost its sign.
        if (typeof entry !== 'string' || !/^['=]./.test(entry)) continue;
        if (grid.formula(row, column) || grid.value(row, column) !== entry) continue;
        const isFormula = entry.startsWith('=');
        const text = isFormula ? entry : entry.slice(1);
        const last = runs[runs.length - 1];
        const goesOn =
          last?.at.sheet === area.sheet &&
          last.at.left === column &&
          last.at.bottom === row - 1 &&
          last.isFormula === isFormula;
        if (goesOn) {
          last.at.bottom = row;
          last.entries.push(text);
        } else runs.push({ at: cellAt(area.sheet, row, column), entries: [text], isFormula });
      }
  }
  return runs.flatMap(({ at, entries, isFormula }): Step[] => [
    ...(isFormula ? [{ do: 'style' as const, ...stepOn(at), look: { number: 'General' } }] : []),
    { do: 'write', ...stepOn(at), cells: entries.map((entry) => [entry]) },
  ]);
}
/** The labels that a change turns into others which their columns have already. */
function mergedBy(change: BookChange, was: BookRead, is: BookRead): Merged[] {
  if (!['set', 'clean', 'replace'].includes(change.kind)) return [];
  const all = new Map<string, Merged>();
  for (const area of touched(change)) {
    const [old, next] = [was, is].map(({ grids }) => grids.get(area.sheet));
    for (const { body, columns } of was.blocks.get(area.sheet) ?? [])
      for (const { column, name } of columns) {
        if (!old || !next || column < area.left || column > area.right) continue;
        const counts = new Map<Cell, { was: number; is: number }>();
        const count = (value: Cell, when: 'was' | 'is') => {
          const own = counts.get(value) ?? { was: 0, is: 0 };
          own[when]++;
          counts.set(value, own);
        };
        const turned: [from: string, to: string][] = [];
        for (let row = body.top; row <= body.bottom; row++) {
          const [from, to] = [old.value(row, column), next.value(row, column)];
          count(from, 'was');
          count(to, 'is');
          if (from === to || next.formula(row, column) || row < area.top || row > area.bottom)
            continue;
          if (typeof from === 'string' && typeof to === 'string') turned.push([from, to]);
        }
        for (const [from, to] of turned) {
          const [gone, more] = [counts.get(from)!, counts.get(to)!];
          // As many as before are only in other rows. A new label takes nobody's place.
          if (!more.was || more.is <= more.was || gone.is >= gone.was || isSameLabel(from, to))
            continue;
          const key = JSON.stringify([area.sheet, column, plainLabel(from), plainLabel(to)]);
          const own = all.get(key) ?? {
            ...{ from: from.trim(), to: to.trim() },
            ...{ column: name || columnName(column), count: 0 },
          };
          own.count++;
          all.set(key, own);
        }
      }
  }
  return [...all.values()].sort((a, b) => b.count - a.count);
}
/** A step in a way that Excel does with it what is meant. */
function asExcelTakesIt(step: Step, { info }: BookRead): Step[] {
  if (step.do === 'style' && step.look.number)
    return [
      { ...step, look: { ...step.look, number: asDollars(step.look.number, info.currency) } },
    ];
  if (step.do !== 'write') return [step];
  // The total row of a native table: written together with rows above it, Excel leaves it empty.
  const { sheet, top, bottom, left, right } = parseArea(step.range, step.sheet)!;
  const tables = info.sheets.find(({ name }) => name === sheet)?.tables ?? [];
  const total = tables.flatMap(({ range, totals }) => {
    const own = parseArea(range, sheet)!;
    const beside = left <= own.right + 1 && right >= own.left;
    return totals && beside && own.bottom > top && own.bottom <= bottom ? [own.bottom] : [];
  })[0];
  if (total === undefined) return [step];
  return [
    [top, total - 1],
    [total, total],
    [total + 1, bottom],
  ].flatMap(([from, to]): Step[] => {
    const cells = step.cells.slice(from - top, to - top + 1);
    const says = cells.some((row) => row.some((entry) => entry !== null));
    return says
      ? [{ ...step, ...stepOn({ sheet, top: from, bottom: to, left, right }), cells }]
      : [];
  });
}
/** Works out the operations of an answer, each as far as it can be made. */
export function resolveChanges(
  operations: unknown,
  read: BookRead,
  {
    currency = '$',
    can = {},
    only,
    shifts = [],
    keep = [],
  }: {
    currency?: string;
    can?: BookAbilities;
    /** Nothing but these cells may change. */
    only?: Area[];
    /** What has come and gone since the model saw the workbook, and what was written then. */
    shifts?: Shift[];
    keep?: Area[];
  } = {},
): Resolved {
  const given = Array.isArray(operations)
    ? operations
    : operations === undefined || operations === null
      ? []
      : [operations];
  let draft = new Draft(read, shifts);
  const changes: { change: BookChange; from: number; probes: ReturnType<typeof probesOf> }[] = [];
  const beyond: BookChange[] = [];
  const refused: { i: number; why: string }[] = [];
  const idle: string[] = [];
  for (const { op, i, also } of arranged(given, read)) {
    const name = String(op.op ?? '');
    const number = (part: number) => `c${i + 1}${part ? String.fromCharCode(97 + part) : ''}`;
    try {
      if (name === 'undo') {
        if (!can.undo) refuse('there is nothing to take back');
        const requests = Math.max(1, Math.round(Number(op.requests)) || 1);
        const change: BookChange = { id: number(0), op: i, kind: 'undo', requests, steps: [] };
        changes.push({ change, from: 0, probes: { cells: [], count: 0 } });
        continue;
      }
      const run = Object.prototype.hasOwnProperty.call(OPERATIONS, name)
        ? OPERATIONS[name]
        : refuse(`there is no such operation. There are ${Object.keys(OPERATIONS).join(', ')}`);
      const desk: Desk = {
        ...{ read: draft.read, shifts: draft.shifts, currency, keep },
        undo: can.undo,
      };
      [run(desk, op)].flat().forEach((made, part) => {
        const change = { ...made, id: number(part), op: i, ...(also && { also }) } as BookChange;
        change.steps = change.steps.flatMap((step) => asExcelTakesIt(step, draft.read));
        const allowed = only?.flatMap((area) => areaNow(area, draft.shifts) ?? []);
        if (allowed && !touched(change).every((area) => allowed.some((one) => contains(one, area))))
          return void beyond.push(change);
        const probes = probesOf(change, draft.read);
        const { read: was } = draft;
        draft.make(change.steps);
        const again = writtenAgain(change.steps, draft.read);
        if (again.length) {
          change.steps = [...change.steps, ...again];
          draft.make(again);
        }
        const merged = mergedBy(change, was, draft.read);
        if (merged.length) change.merged = merged;
        changes.push({ change, from: draft.shifts.length, probes });
      });
    } catch (error) {
      if (error instanceof Refusal && error.needless) {
        idle.push(`${name}: ${error.message}`);
        continue;
      }
      refused.push({
        i,
        why: `${i + 1}. ${name || 'an operation'}: ${(error as Error).message}`,
      });
      if (error instanceof Refusal) continue;
      // It may have been made in part: from the start again, without it.
      draft = new Draft(read, shifts);
      changes.forEach(({ change }) => draft.make(change.steps));
    }
  }
  return {
    changes: changes.map(({ change, from, probes }) => {
      const later = draft.shifts.slice(from);
      const at = change.at && areaNow(change.at, later);
      const preview = previewOf(change, probes, draft.read, later);
      return { ...change, at, ...(preview && { preview }) } as BookChange;
    }),
    refused: refused.sort((a, b) => a.i - b.i).map(({ why }) => why),
    needless: idle,
    beyond,
    before: read,
    after: draft.read,
    shifts: draft.shifts.slice(shifts.length),
  };
}

/** The cells that were there and that a change is about. */
export function touched(change: BookChange): Area[] {
  switch (change.kind) {
    case 'replace':
    case 'format':
    case 'delete':
      return change.areas;
    case 'undo':
    case 'sheet':
    case 'rename':
    case 'drop':
    case 'chart':
    case 'rechart':
    case 'unchart':
    case 'view':
      return [];
    default:
      return [change.area];
  }
}
