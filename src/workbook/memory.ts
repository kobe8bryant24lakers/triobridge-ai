// A workbook in memory that behaves like Excel, for the browser demo and the tests.
import { blocksOf } from './blocks';
import { evaluate, type Place } from './calc';
import { dateIn, numberIn } from './numbers';
import {
  addressOf,
  adjusted,
  columnsOf,
  parseArea,
  rowsOf,
  shifted,
  type Area,
  type Shift,
} from './refs';
import {
  isError,
  type BookInfo,
  type Cell,
  type ChartSpec,
  type Entry,
  type Look,
  type LookKey,
  type Reply,
  type Rule,
  type SheetInfo,
  type Step,
  type WorkbookAccess,
} from './types';

interface Stored {
  value: Cell;
  formula?: string;
  look: Look;
}
interface Sheet {
  name: string;
  cells: Map<string, Stored>;
  widths: Map<number, number>;
  tables: { name: string; area: Area; style?: string }[];
  charts: (ChartSpec & { name: string })[];
  rules: { id: string; range: string; rule: Rule }[];
  options: { range: string; list: string[] }[];
  hidden?: boolean;
  locked?: boolean;
  frozen?: { rows: number; columns: number };
  filter?: { range: string; hides: boolean };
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
  /** Makes a step fail with what this returns. */
  refuse?: (step: Step) => string | undefined;
  onChange?: () => void;
}

const PLAIN: Required<Omit<Look, 'lines'>> & Pick<Look, 'lines'> = {
  ...{ number: 'General', bold: false, italic: false, underline: false, color: '#000000' },
  ...{ fill: 'none', size: 11, font: 'Aptos Narrow', align: 'general', wrap: false, lines: {} },
};
const key = (row: number, column: number) => `${row},${column}`;
const placeOf = (one: string) => one.split(',').map(Number) as [number, number];

/** What Excel makes of something typed into a cell with this format. */
function typed(entry: string, look: Look): Pick<Stored, 'value' | 'formula'> & { number?: string } {
  if (look.number === '@') return { value: entry };
  if (entry.startsWith("'")) return { value: entry.slice(1) };
  if (/^=./.test(entry)) return { value: null, formula: entry };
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

export function memoryWorkbook(start: MemorySheet[]): MemoryWorkbook {
  const id = 'book';
  let last = 0;
  let known = new Map<string, Cell>();
  const under = new Set<string>();

  const sheetOf = (name: string): Sheet => {
    const found = book.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
    if (!found) throw new Error(`There is no sheet ${name}.`);
    return found;
  };
  const areaIn = (sheet: string, range: string): Area => {
    const area = parseArea(range, sheet);
    if (!area) throw new Error(`${range} is no range.`);
    return area;
  };
  function extentOf({ cells }: Sheet) {
    const filled = [...cells].filter(([, { value, formula }]) => value !== null || formula);
    const places = filled.map(([at]) => placeOf(at));
    return {
      rows: Math.max(0, ...places.map(([row]) => row)),
      columns: Math.max(0, ...places.map(([, column]) => column)),
      top: Math.min(Infinity, ...places.map(([row]) => row)),
      left: Math.min(Infinity, ...places.map(([, column]) => column)),
    };
  }
  function valueAt({ sheet, row, column }: Place): Cell {
    const cell = sheetOf(sheet).cells.get(key(row, column));
    if (!cell?.formula) return cell?.value ?? null;
    const at = `${sheet.toLowerCase()}!${key(row, column)}`;
    const before = known.get(at);
    if (before !== undefined) return before;
    if (under.has(at)) return 0;
    under.add(at);
    const value = evaluate(
      cell.formula,
      { sheet, row, column },
      {
        cell: (name, r, c) => valueAt({ sheet: name, row: r, column: c }),
        extent: (name) => {
          const own = book.sheets.find((one) => one.name.toLowerCase() === name.toLowerCase());
          return own && extentOf(own);
        },
      },
    );
    under.delete(at);
    const result = value === undefined ? '#NAME?' : value;
    known.set(at, result);
    return result;
  }
  const cellOf = (sheet: Sheet, row: number, column: number): Stored => {
    const at = key(row, column);
    const found = sheet.cells.get(at) ?? { value: null, look: {} };
    sheet.cells.set(at, found);
    return found;
  };
  function enter(sheet: Sheet, row: number, column: number, entry: Entry) {
    if (entry === null) return;
    const cell = cellOf(sheet, row, column);
    if (entry === '') {
      cell.value = null;
      cell.formula = undefined;
      return;
    }
    if (typeof entry !== 'string') {
      cell.value = cell.look.number === '@' ? String(entry) : entry;
      cell.formula = undefined;
      return;
    }
    const { value, formula, number } = typed(entry, cell.look);
    cell.value = value;
    cell.formula = formula;
    if (number) cell.look = { ...cell.look, number };
  }
  const lookAt = (sheet: Sheet, row: number, column: number, keys: LookKey[]): Look => {
    const own = sheet.cells.get(key(row, column))?.look ?? {};
    return Object.fromEntries(keys.map((one) => [one, own[one] ?? PLAIN[one]]));
  };
  const same = (one: unknown, other: unknown) => JSON.stringify(one) === JSON.stringify(other);
  function blocks<T>(area: Area, valueOf: (row: number, column: number) => T) {
    const { top, left, sheet } = area;
    return blocksOf(
      rowsOf(area),
      columnsOf(area),
      (row, column) => valueOf(top + row, left + column),
      same,
    ).map((one) => ({
      range: addressOf(
        {
          sheet,
          top: top + one.top,
          left: left + one.left,
          bottom: top + one.bottom,
          right: left + one.right,
        },
        false,
      ),
      value: one.value,
    }));
  }

  /** Cells come or go, and everything that refers to them follows. */
  function shift(change: Shift) {
    const { area, added, along } = change;
    const sheet = sheetOf(area.sheet);
    const count = along === 'rows' ? rowsOf(area) : columnsOf(area);
    const [from, to] = along === 'rows' ? [area.top, area.bottom] : [area.left, area.right];
    const cells = new Map<string, Stored>();
    for (const [at, cell] of sheet.cells) {
      const [row, column] = placeOf(at);
      const beside =
        along === 'rows'
          ? column >= area.left && column <= area.right
          : row >= area.top && row <= area.bottom;
      const own = along === 'rows' ? row : column;
      if (!beside || own < from) cells.set(at, cell);
      else if (added || own > to) {
        const by = added ? count : -count;
        cells.set(along === 'rows' ? key(row + by, column) : key(row, column + by), cell);
      }
    }
    sheet.cells = cells;
    if (added && from > 1)
      // New cells look like those before them.
      for (const [at, cell] of [...cells]) {
        const [row, column] = placeOf(at);
        const before =
          along === 'rows'
            ? row === from - 1 && column >= area.left && column <= area.right
            : column === from - 1 && row >= area.top && row <= area.bottom;
        for (let i = 0; before && i < count; i++)
          cells.set(along === 'rows' ? key(from + i, column) : key(row, from + i), {
            value: null,
            look: { ...cell.look },
          });
      }
    for (const one of book.sheets)
      for (const cell of one.cells.values())
        if (cell.formula) cell.formula = adjusted(cell.formula, one.name, change);
    const moved = (range: string) => adjusted(`=${range}`, sheet.name, change).slice(1);
    for (const table of sheet.tables) {
      const next = parseArea(moved(addressOf(table.area, false)), sheet.name);
      if (next) table.area = next;
    }
    sheet.rules = sheet.rules
      .map((one) => ({ ...one, range: moved(one.range) }))
      .filter(({ range }) => !range.includes('#'));
    sheet.options = sheet.options
      .map((one) => ({ ...one, range: moved(one.range) }))
      .filter(({ range }) => !range.includes('#'));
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
    const rows = Array.from({ length: rowsOf(area) }, (_, i) => {
      const row = area.top + i;
      const columns = Array.from({ length: columnsOf(area) }, (_one, c) => area.left + c);
      return {
        row,
        values: columns.map((column) => valueAt({ sheet: sheet.name, row, column })),
        cells: columns.map((column) => sheet.cells.get(key(row, column))),
      };
    });
    const sorted = [...rows].sort((one, other) => {
      for (const { column, down } of by) {
        const [a, b] = [one.values[column], other.values[column]];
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
        else
          sheet.cells.set(at, {
            ...cell,
            ...(cell.formula && { formula: shifted(cell.formula, area.top + i - row, 0) }),
          });
      }),
    );
  }

  const READS: Step['do'][] = ['cells', 'looks', 'select'];
  function carryOut(step: Step): Reply {
    const refused = book.refuse?.(step);
    if (refused) throw new Error(refused);
    if (step.do === 'addSheet') {
      if (book.sheets.some(({ name }) => name.toLowerCase() === step.name.toLowerCase()))
        throw new Error(`There is a sheet ${step.name} already.`);
      const at = step.after ? book.sheets.indexOf(sheetOf(step.after)) + 1 : book.sheets.length;
      book.sheets.splice(at, 0, empty(step.name));
      return { name: step.name };
    }
    if (step.do === 'removeSheet' || step.do === 'renameSheet') {
      const sheet = sheetOf(step.name);
      const lost = step.do === 'removeSheet';
      if (lost && book.sheets.length < 2) throw new Error('A workbook needs a sheet.');
      if (lost) book.sheets.splice(book.sheets.indexOf(sheet), 1);
      else sheet.name = step.to;
      if (book.active === step.name) book.active = lost ? book.sheets[0].name : step.to;
      return {};
    }
    const sheet = sheetOf(step.sheet);
    if (sheet.locked && !READS.includes(step.do))
      throw new Error(`The sheet ${sheet.name} is protected.`);
    const area = 'range' in step && step.range ? areaIn(sheet.name, step.range) : undefined;
    switch (step.do) {
      case 'cells': {
        const { top, left } = area!;
        const formulas: [number, number, string][] = [];
        const values = Array.from({ length: rowsOf(area!) }, (_, r) =>
          Array.from({ length: columnsOf(area!) }, (_one, c) => {
            const formula = sheet.cells.get(key(top + r, left + c))?.formula;
            if (formula) formulas.push([r, c, formula]);
            return valueAt({ sheet: sheet.name, row: top + r, column: left + c });
          }),
        );
        const formats = blocks(
          area!,
          (row, column) => lookAt(sheet, row, column, ['number']).number!,
        );
        return {
          values,
          formulas,
          formats: formats.map(({ range, value }) => ({ range, code: value })),
        };
      }
      case 'looks':
        return {
          blocks: blocks(area!, (row, column) => lookAt(sheet, row, column, step.keys)).map(
            ({ range, value }) => ({ range, look: value }),
          ),
        };
      case 'write':
        step.cells.forEach((row, r) =>
          row.forEach((entry, c) => enter(sheet, area!.top + r, area!.left + c, entry)),
        );
        return {};
      case 'style':
        for (let row = area!.top; row <= area!.bottom; row++)
          for (let column = area!.left; column <= area!.right; column++) {
            const cell = cellOf(sheet, row, column);
            cell.look = { ...cell.look, ...step.look };
          }
        return {};
      case 'width': {
        const { left, right } = area!;
        const widths: number[] = [];
        for (let column = left; column <= right; column++) {
          const before = sheet.widths.get(column) ?? 8;
          widths.push(before);
          const longest = Math.max(
            0,
            ...[...sheet.cells].flatMap(([at]) => {
              const [row, own] = placeOf(at);
              return own === column
                ? [String(valueAt({ sheet: sheet.name, row, column }) ?? '').length]
                : [];
            }),
          );
          sheet.widths.set(
            column,
            step.to === 'fit'
              ? Math.max(before, Math.min(60, longest + 2))
              : step.to[column - left],
          );
        }
        return { widths };
      }
      case 'insert':
      case 'delete':
        shift({
          area: area!,
          added: step.do === 'insert',
          along: step.move === 'down' || step.move === 'up' ? 'rows' : 'columns',
        });
        return {};
      case 'sort':
        sort(sheet, area!, step.by);
        return {};
      case 'addTable': {
        const name = step.name ?? `Table${++last}`;
        if (
          book.sheets.some(({ tables }) =>
            tables.some((one) => one.name.toLowerCase() === name.toLowerCase()),
          )
        )
          throw new Error(`There is a table ${name} already.`);
        sheet.tables.push({ name, area: area!, style: step.style });
        for (let column = area!.left; column <= area!.right; column++) {
          const cell = cellOf(sheet, area!.top, column);
          cell.value = String(cell.value ?? `Column${column - area!.left + 1}`);
          cell.formula = undefined;
        }
        return { name };
      }
      case 'removeTable':
      case 'resizeTable': {
        const table = sheet.tables.find(({ name }) => name === step.name);
        if (!table) throw new Error(`There is no table ${step.name}.`);
        if (step.do === 'resizeTable') table.area = area!;
        else sheet.tables = sheet.tables.filter((one) => one !== table);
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
      case 'addRule': {
        const name = `rule-${++last}`;
        sheet.rules.push({ id: name, range: step.range, rule: step.rule });
        return { name };
      }
      case 'removeRule':
        sheet.rules = sheet.rules.filter((one) => one.id !== step.id);
        return {};
      case 'options': {
        const before = sheet.options.find(({ range }) => range === step.range)?.list ?? null;
        sheet.options = sheet.options.filter(({ range }) => range !== step.range);
        if (step.list) sheet.options.push({ range: step.range, list: step.list });
        return { list: before };
      }
      case 'freeze': {
        const before = sheet.frozen ?? { rows: 0, columns: 0 };
        const { rows, columns } = step;
        sheet.frozen = rows || columns ? { rows, columns } : undefined;
        return { frozen: before };
      }
      case 'filter': {
        const before = sheet.filter?.range ?? null;
        sheet.filter = step.range ? { range: step.range, hides: false } : undefined;
        return { range: before };
      }
      case 'select':
        book.active = sheet.name;
        book.selected = [step.range];
        return {};
    }
  }

  const empty = (name: string): Sheet => ({
    ...{
      name,
      cells: new Map(),
      widths: new Map(),
      tables: [],
      charts: [],
      rules: [],
      options: [],
    },
  });
  const infoOf = (sheet: Sheet): SheetInfo => {
    const { rows, columns, top, left } = extentOf(sheet);
    return {
      name: sheet.name,
      ...(rows && {
        used: addressOf({ sheet: sheet.name, top, left, bottom: rows, right: columns }, false),
      }),
      ...(sheet.hidden && { hidden: true }),
      ...(sheet.locked && { locked: true }),
      tables: sheet.tables.map(({ name, area }) => ({ name, range: addressOf(area, false) })),
      charts: sheet.charts.map(({ name, title, type }) => ({ name, title, type })),
      ...(sheet.frozen && { frozen: sheet.frozen }),
      ...(sheet.filter && { filter: sheet.filter }),
    };
  };
  const book: MemoryWorkbook = {
    log: [],
    sheets: start.map(({ name, hidden, locked }) => ({ ...empty(name), hidden, locked })),
    active: start[0].name,
    selected: ['A1'],
    type(address, entry) {
      const area = parseArea(address, book.active)!;
      enter(sheetOf(area.sheet), area.top, area.left, entry);
      known = new Map();
    },
    async overview(): Promise<BookInfo> {
      const { active, selected, sheets } = book;
      return { id, name: 'Demo.xlsx', sheets: sheets.map(infoOf), active, selected: [...selected] };
    },
    async run(steps, asked) {
      const replies: Reply[] = [];
      if (asked !== id) return { replies, failed: 'Another workbook is in front.' };
      let changed = false;
      try {
        for (const step of steps) {
          replies.push(carryOut(step));
          if (READS.includes(step.do)) continue;
          changed = true;
          known = new Map();
          const where =
            'sheet' in step ? `${step.sheet}${'range' in step ? `!${step.range}` : ''}` : step.name;
          book.log.push(`${step.do} ${where}`);
        }
        return { replies };
      } catch (error) {
        return { replies, failed: (error as Error).message };
      } finally {
        if (changed) book.onChange?.();
      }
    },
  };
  start.forEach(({ name, cells, formats = {} }) => {
    const sheet = sheetOf(name);
    for (const [range, number] of Object.entries(formats)) {
      const { top, left, bottom, right } = areaIn(name, range);
      for (let row = top; row <= bottom; row++)
        for (let column = left; column <= right; column++)
          cellOf(sheet, row, column).look = { number };
    }
    cells.forEach((row, r) =>
      row.forEach((entry, c) => {
        // What stands there already is what it is: a text stays one.
        const text = typeof entry === 'string' && !entry.startsWith('=') && entry !== '';
        enter(sheet, r + 1, c + 1, text ? `'${entry}` : entry);
      }),
    );
  });
  return book;
}
