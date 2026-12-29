// Works out formulas, as far as that is possible without Excel: for a look at what a change will
// give before it is made, and for the workbook in memory that the tests and the demo use. What it
// doesn't know it leaves to Excel.
import { addressOf, referencesIn, sizeOf, type Area } from './refs';
import { dateIn, fromParts, partsOf, shownAs } from './numbers';
import { isError, type Cell } from './types';

/** The cells that formulas read. */
export interface Sheets {
  /** The value of a cell; undefined when it isn't known. */
  cell(sheet: string, row: number, column: number): Cell | undefined;
  /** How far a sheet is filled; undefined when there is none of that name. */
  extent(sheet: string): { rows: number; columns: number } | undefined;
  /** Longer ranges that formulas have read, for the others that need the same. */
  ranges?: Map<string, Cell[][]>;
}
export interface Place {
  sheet: string;
  row: number;
  column: number;
}

/** It can't be worked out here. Excel may know it. */
class Unknown extends Error {}
/** No formula looks like this. */
class Malformed extends Error {}

type Matrix = Cell[][];
/** A value, or cells: some functions look at where they are. */
type Result = Cell | { cells: Matrix; area?: Area };
const isRange = (value: Result): value is { cells: Matrix; area?: Area } =>
  typeof value === 'object' && value !== null;

type Node =
  | { kind: 'value'; value: Cell }
  | { kind: 'area'; area: Area }
  | { kind: 'call'; name: string; args: (Node | undefined)[] }
  | { kind: 'sign'; negative: boolean; of: Node }
  | { kind: 'percent'; of: Node }
  | { kind: 'both'; operator: string; left: Node; right: Node }
  /** Something of Excel that isn't followed here: a table's column, a name, an array. */
  | { kind: 'unknown'; what: string };

const TOKEN =
  /^\s*(?:("(?:[^"]|"")*")|(\d+(?:\.\d*)?(?:E[+-]?\d+)?|\.\d+)|(#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!))|(<>|<=|>=|[-+*/^&=<>%(),;{}:#@]))/i;
const PREFIX = /^\s*(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/u;
const CELLS =
  /^\s*(?:\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\p{L}\p{N}_.([])/iu;
const WORD = /^\s*[\p{L}_\\][\p{L}\p{N}_.\\]*/u;

interface Token {
  kind: 'text' | 'number' | 'error' | 'sign' | 'area' | 'word' | 'other' | 'space';
  text: string;
}
function tokensOf(formula: string): Token[] {
  const tokens: Token[] = [];
  let rest = formula.replace(/^\s*=/, '');
  const take = (kind: Token['kind'], text: string) => {
    tokens.push({ kind, text: text.trim() });
    rest = rest.slice(text.length);
  };
  while (rest.trim()) {
    const prefix = PREFIX.exec(rest)?.[0] ?? '';
    const cells = CELLS.exec(rest.slice(prefix.length));
    if (cells && (prefix || !/^\s/.test(cells[0]) || !tokens.length)) {
      take('area', prefix + cells[0]);
      continue;
    }
    // A space between two ranges is where they meet.
    if (
      /^\s/.test(rest) &&
      tokens[tokens.length - 1]?.kind === 'area' &&
      CELLS.test(rest.trimStart())
    ) {
      tokens.push({ kind: 'space', text: ' ' });
      rest = rest.trimStart();
      continue;
    }
    if (prefix) {
      take('other', prefix);
      continue;
    }
    if (cells) {
      take('area', cells[0]);
      continue;
    }
    const found = TOKEN.exec(rest);
    if (found) {
      const [all, text, number, error] = found;
      take(text ? 'text' : number ? 'number' : error ? 'error' : 'sign', all);
      continue;
    }
    const word = WORD.exec(rest);
    if (word) {
      take('word', word[0]);
      continue;
    }
    if (/^\s*\[/.test(rest)) {
      let depth = 0;
      let end = rest.indexOf('[');
      do {
        if (rest[end] === "'") end++;
        else if (rest[end] === '[') depth++;
        else if (rest[end] === ']') depth--;
        end++;
      } while (depth > 0 && end < rest.length);
      if (depth) throw new Malformed();
      take('other', rest.slice(0, end));
      continue;
    }
    throw new Malformed();
  }
  return tokens;
}

/** Reads a formula. What binds more loosely comes first. */
class Parser {
  private at = 0;
  constructor(
    private readonly tokens: Token[],
    private readonly sheet: string,
  ) {}

  private get next(): Token | undefined {
    return this.tokens[this.at];
  }
  private sign(...some: string[]): string | undefined {
    const { next } = this;
    if (next?.kind !== 'sign' || !some.includes(next.text)) return undefined;
    this.at++;
    return next.text;
  }
  whole(): Node {
    const node = this.level(0);
    if (this.next) throw new Malformed();
    return node;
  }
  private static readonly LEVELS = [
    ['=', '<>', '<', '>', '<=', '>='],
    ['&'],
    ['+', '-'],
    ['*', '/'],
    ['^'],
  ];
  private level(depth: number): Node {
    const signs = Parser.LEVELS[depth];
    if (!signs) return this.signed();
    let left = this.level(depth + 1);
    for (let operator = this.sign(...signs); operator; operator = this.sign(...signs))
      left = { kind: 'both', operator, left, right: this.level(depth + 1) };
    return left;
  }
  private signed(): Node {
    const sign = this.sign('-', '+', '@');
    if (sign === '@') return { kind: 'unknown', what: sign, ...(void this.signed(), {}) };
    if (sign) return { kind: 'sign', negative: sign === '-', of: this.signed() };
    let node = this.single();
    for (;;) {
      if (this.sign('%')) node = { kind: 'percent', of: node };
      else if (this.sign('#')) node = { kind: 'unknown', what: '#' };
      else if (this.sign(':') || this.next?.kind === 'space') {
        if (this.next?.kind === 'space') this.at++;
        this.single();
        node = { kind: 'unknown', what: 'range' };
      } else return node;
    }
  }
  private single(): Node {
    const token = this.next;
    if (!token) throw new Malformed();
    this.at++;
    const { kind, text } = token;
    if (kind === 'number') return { kind: 'value', value: Number(text) };
    if (kind === 'text') return { kind: 'value', value: text.slice(1, -1).replace(/""/g, '"') };
    if (kind === 'error') return { kind: 'value', value: text.toUpperCase() };
    if (kind === 'area') return { kind: 'area', area: referencesIn(`=${text}`, this.sheet)[0] };
    if (kind === 'other') {
      // Sheet!Name, or what is in the brackets of a table.
      const of = text.endsWith('!') && this.single();
      // Sheet!#REF!: what it referred to is gone.
      if (of && of.kind === 'value' && isError(of.value)) return of;
      return { kind: 'unknown', what: text };
    }
    if (kind === 'word') {
      if (this.next?.text === '(' && this.next.kind === 'sign') return this.call(text);
      if (this.next?.kind === 'other') {
        this.at++;
        return { kind: 'unknown', what: text };
      }
      if (/^(?:TRUE|FALSE)$/i.test(text)) return { kind: 'value', value: /^T/i.test(text) };
      return { kind: 'unknown', what: text };
    }
    if (text === '(') {
      const node = this.level(0);
      if (this.sign(')')) return node;
      // Several ranges at once.
      while (this.sign(',')) this.level(0);
      if (!this.sign(')')) throw new Malformed();
      return { kind: 'unknown', what: 'union' };
    }
    if (text === '{') {
      for (let depth = 1; depth; this.at++) {
        if (!this.next || this.next.text === '{') throw new Malformed();
        if (this.next.text === '}') depth--;
      }
      return { kind: 'unknown', what: 'array' };
    }
    throw new Malformed();
  }
  private call(name: string): Node {
    this.at++;
    const args: (Node | undefined)[] = [];
    if (this.sign(')')) return { kind: 'call', name: name.toUpperCase(), args };
    for (;;) {
      const empty =
        this.next?.kind === 'sign' && (this.next.text === ',' || this.next.text === ')');
      args.push(empty ? undefined : this.level(0));
      if (this.sign(',')) continue;
      if (this.sign(')')) return { kind: 'call', name: name.toUpperCase(), args };
      throw new Malformed();
    }
  }
}

/** Whether something is no formula at all, whatever functions and names there are. */
export function malformed(formula: string): boolean {
  try {
    new Parser(tokensOf(formula), '').whole();
    return false;
  } catch {
    return true;
  }
}

/** How many arguments functions take, where Excel turns down any other number. */
const ARGUMENTS: Record<string, [least: number, most: number]> = {
  ...{ IF: [2, 3], IFERROR: [2, 2], IFNA: [2, 2], NOT: [1, 1], COUNTIF: [2, 2], SUMIF: [2, 3] },
  ...{ AVERAGEIF: [2, 3], VLOOKUP: [3, 4], HLOOKUP: [3, 4], XLOOKUP: [3, 6], MATCH: [2, 3] },
  ...{ INDEX: [2, 4], LARGE: [2, 2], SMALL: [2, 2], RANK: [2, 3], COUNTBLANK: [1, 1] },
  ...{ ROUND: [2, 2], ROUNDUP: [2, 2], ROUNDDOWN: [2, 2], INT: [1, 1], ABS: [1, 1], MOD: [2, 2] },
  ...{ LEFT: [1, 2], RIGHT: [1, 2], MID: [3, 3], LEN: [1, 1], TRIM: [1, 1], UPPER: [1, 1] },
  ...{ LOWER: [1, 1], PROPER: [1, 1], FIND: [2, 3], SEARCH: [2, 3], SUBSTITUTE: [3, 4] },
  ...{ REPLACE: [4, 4], TEXT: [2, 2], VALUE: [1, 1], DATE: [3, 3], YEAR: [1, 1], MONTH: [1, 1] },
  ...{ DAY: [1, 1], WEEKDAY: [1, 2], EDATE: [2, 2], EOMONTH: [2, 2], DATEDIF: [3, 3] },
  ...{ TODAY: [0, 0], NOW: [0, 0], ISBLANK: [1, 1], ISNUMBER: [1, 1], ISTEXT: [1, 1] },
};
/** The first function of a formula with a number of arguments that it doesn’t take, in words. */
export function wrongArguments(formula: string): string | undefined {
  const inCall = (name: string, count: number): string | undefined => {
    const pairs = 'a range and a criterion, and more such pairs';
    const takes =
      name === 'COUNTIFS'
        ? count < 2 || count % 2
          ? pairs
          : ''
        : /^(?:SUM|AVERAGE|MAX|MIN)IFS$/.test(name)
          ? count < 3 || !(count % 2)
            ? `the range to ${name === 'SUMIFS' ? 'add up' : 'look at'}, then ${pairs}`
            : ''
          : undefined;
    if (takes !== undefined)
      return (
        takes && `${name} takes ${takes}, and has ${count} argument${count === 1 ? '' : 's'} here`
      );
    const [least, most] = Object.prototype.hasOwnProperty.call(ARGUMENTS, name)
      ? ARGUMENTS[name]
      : [0, Infinity];
    if (count >= least && count <= most) return undefined;
    return `${name} takes ${least === most ? least || 'no' : `${least} to ${most}`} argument${most === 1 ? '' : 's'}, and has ${count} here`;
  };
  const inside = (node: Node | undefined): string | undefined => {
    if (!node) return undefined;
    if (node.kind === 'both') return inside(node.left) || inside(node.right);
    if (node.kind === 'sign' || node.kind === 'percent') return inside(node.of);
    if (node.kind !== 'call') return undefined;
    return (
      inCall(node.name, node.args.length) ||
      node.args.map(inside).find((wrong) => wrong !== undefined && wrong !== '')
    );
  };
  try {
    return inside(new Parser(tokensOf(formula), '').whole()) || undefined;
  } catch {
    return undefined;
  }
}

/** As many cells as are looked at for one formula. */
const MOST_CELLS = 300_000;

/** The cell whose formula is worked out: ROW() and COLUMN() tell where it is. */
let here: Place = { sheet: '', row: 1, column: 1 };
/** What a formula gives where it stands, or undefined when that can't be told here. */
export function evaluate(formula: string, at: Place, book: Sheets): Cell | undefined {
  const before = here;
  try {
    here = at;
    const value = work(new Parser(tokensOf(formula), at.sheet).whole(), book);
    return single(value) ?? 0;
  } catch (error) {
    if (error instanceof Unknown || error instanceof Malformed) return undefined;
    if (isError((error as { code?: string }).code)) return (error as { code: string }).code;
    throw error;
  } finally {
    // The cells it needs may have been worked out on the way.
    here = before;
  }
}

/** Functions that give a date. */
const DATES = /^(?:DATE|EDATE|EOMONTH|WORKDAY(?:\.INTL)?|TODAY|DATEVALUE)$/;
/**
 * The number format that shows what a formula gives, when that is a date: the one of the date it
 * starts from. `formatAt` says how cells with dates look, and nothing of others.
 */
export function dateFormatOf(
  formula: string,
  sheet: string,
  formatAt: (area: Area) => string | undefined,
): string | undefined {
  const any = (...nodes: (Node | undefined)[]) => nodes.map(of).find(Boolean);
  const of = (node: Node | undefined): string | undefined => {
    if (node?.kind === 'area') return formatAt(node.area);
    if (node?.kind === 'both') {
      const [left, right] = [of(node.left), of(node.right)];
      // A day and some more are a day. What is between two days is none.
      if (node.operator === '+') return left && right ? undefined : (left ?? right);
      return node.operator === '-' && !right ? left : undefined;
    }
    if (node?.kind !== 'call') return undefined;
    const { name, args } = node;
    if (DATES.test(name)) return any(...args) ?? 'yyyy-mm-dd';
    switch (name) {
      case 'IF':
      case 'CHOOSE':
        return any(...args.slice(1));
      case 'IFS':
        return any(...args.filter((_, i) => i % 2 === 1));
      case 'IFERROR':
      case 'IFNA':
      case 'MAX':
      case 'MIN':
        return any(...args);
      case 'MAXIFS':
      case 'MINIFS':
      case 'INDEX':
        return of(args[0]);
      case 'LOOKUP':
      case 'XLOOKUP':
        return of(args[2] ?? args[1]);
      case 'VLOOKUP': {
        const [, table, column] = args;
        if (table?.kind !== 'area' || column?.kind !== 'value') return undefined;
        const left = table.area.left + Number(column.value) - 1;
        return formatAt({ ...table.area, left, right: left });
      }
    }
    return undefined;
  };
  try {
    return of(new Parser(tokensOf(formula), sheet).whole());
  } catch {
    return undefined;
  }
}

/** Stops with an error of Excel's. */
const fail = (code: string): never => {
  throw Object.assign(new Error(code), { code });
};
function cellsOf(area: Area, book: Sheets): Matrix {
  const extent = book.extent(area.sheet);
  if (!extent) return fail('#REF!');
  const { rows, columns } = extent;
  const [bottom, right] = [Math.min(area.bottom, rows), Math.min(area.right, columns)];
  const size = sizeOf({ ...area, bottom, right });
  if (size > MOST_CELLS) throw new Unknown();
  const id = size > 50 && book.ranges ? addressOf(area) : '';
  const known = id && book.ranges!.get(id);
  if (known) return known;
  const cells: Matrix = [];
  for (let row = area.top; row <= Math.max(bottom, area.top); row++) {
    const line: Cell[] = [];
    for (let column = area.left; column <= Math.max(right, area.left); column++) {
      const value = book.cell(area.sheet, row, column);
      if (value === undefined) throw new Unknown();
      line.push(value);
    }
    cells.push(line);
  }
  if (id) book.ranges!.set(id, cells);
  return cells;
}
/** One value. What Excel makes of a whole range there depends on its version. */
function single(value: Result): Cell {
  if (!isRange(value)) return value;
  const { cells, area } = value;
  if (cells.length === 1 && cells[0].length === 1 && (!area || sizeOf(area) === 1))
    return cells[0][0];
  throw new Unknown();
}
function number(value: Cell): number {
  if (isError(value)) return fail(value);
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? 1 : 0;
  if (value === null) return 0;
  const plain = value.trim().replace(/,(?=\d{3})/g, '');
  return plain && !Number.isNaN(Number(plain)) ? Number(plain) : fail('#VALUE!');
}
function text(value: Cell): string {
  if (isError(value)) return fail(value);
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return value === null ? '' : typeof value === 'number' ? String(tidy(value)) : value;
}
/** Without the last digits of 0.1 + 0.2, which Excel doesn't show either. */
const tidy = (value: number) => Number(value.toPrecision(15));
function truth(value: Cell): boolean {
  if (isError(value)) return fail(value);
  if (typeof value === 'string')
    return /^true$/i.test(value) || (!/^false$/i.test(value) && fail('#VALUE!'));
  return Boolean(value);
}
const rank = (value: Cell) => (typeof value === 'boolean' ? 2 : typeof value === 'string' ? 1 : 0);
/** Which of two comes first: numbers before texts before TRUE and FALSE. */
function compare(one: Cell, other: Cell): number {
  const [left, right] = [
    one ?? (typeof other === 'string' ? '' : 0),
    other ?? (typeof one === 'string' ? '' : 0),
  ];
  if (rank(left) !== rank(right)) return rank(left) - rank(right);
  if (typeof left === 'string')
    return left.toLowerCase().localeCompare((right as string).toLowerCase());
  return tidy(Number(left)) - tidy(Number(right));
}

function both(operator: string, one: Cell, other: Cell): Cell {
  for (const value of [one, other]) if (isError(value)) return fail(value);
  if (operator === '&') return text(one) + text(other);
  const order = '=<>'.includes(operator[0]) ? compare(one, other) : 0;
  switch (operator) {
    case '=':
      return order === 0;
    case '<>':
      return order !== 0;
    case '<':
      return order < 0;
    case '>':
      return order > 0;
    case '<=':
      return order <= 0;
    case '>=':
      return order >= 0;
  }
  const [left, right] = [number(one), number(other)];
  const result =
    operator === '+'
      ? left + right
      : operator === '-'
        ? left - right
        : operator === '*'
          ? left * right
          : operator === '/'
            ? right === 0
              ? fail('#DIV/0!')
              : left / right
            : left ** right;
  return Number.isFinite(result) ? tidy(result) : fail('#NUM!');
}

function work(node: Node, book: Sheets): Result {
  switch (node.kind) {
    case 'value':
      return isError(node.value) ? fail(node.value) : node.value;
    case 'area':
      return { cells: cellsOf(node.area, book), area: node.area };
    case 'sign': {
      const value = number(single(work(node.of, book)));
      return node.negative ? -value : value;
    }
    case 'percent':
      return number(single(work(node.of, book))) / 100;
    case 'both':
      return both(node.operator, single(work(node.left, book)), single(work(node.right, book)));
    case 'call':
      return call(node.name, node.args, book);
    case 'unknown':
      throw new Unknown();
  }
}

/** What a range that many formulas read has in it, and what that adds up to. */
const numbers = new WeakMap<Matrix, number[]>();
const sums = new WeakMap<number[], number>();
function numbersOf(cells: Matrix): number[] {
  const known = numbers.get(cells);
  if (known) return known;
  const found: number[] = [];
  for (const row of cells)
    for (const cell of row) {
      if (typeof cell === 'number') found.push(cell);
      else if (isError(cell)) return fail(cell);
    }
  numbers.set(cells, found);
  return found;
}
/** The numbers among arguments: in cells only what is one, and written out whatever counts as one. */
function numbersIn(values: Result[]): number[] {
  if (values.length === 1 && isRange(values[0])) return numbersOf(values[0].cells);
  return values.flatMap((value) => (isRange(value) ? numbersOf(value.cells) : [number(value)]));
}
const cellsIn = (value: Result): Matrix => (isRange(value) ? value.cells : [[value]]);

const escaped = (words: string) => words.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** The number that a text says, as Excel reads what is typed: 5, 50% or 2026-03-15. */
function typed(text: string): number | undefined {
  const words = text.trim();
  if (words === '') return undefined;
  if (!Number.isNaN(Number(words))) return Number(words);
  const share = Number(/^(-?[\d.]+)\s*%$/.exec(words)?.[1]);
  if (!Number.isNaN(share)) return share / 100;
  // Which part is the day depends on the country, but not where the year comes first.
  const date = /^\d{4}\D/.test(words) ? dateIn(words) : undefined;
  return date && 'value' in date ? date.value : undefined;
}
/** What a condition of SUMIF and the others says, such as ">5", "North" or "T*". */
export function meets(condition: Cell): (value: Cell) => boolean {
  if (typeof condition !== 'string')
    return (value) => value !== null && !isError(value) && compare(value, condition ?? 0) === 0;
  const [, sign = '=', words] = /^(<>|<=|>=|=|<|>)?(.*)$/s.exec(condition)!;
  const plain = typed(words);
  if (plain !== undefined)
    return (value) => {
      const own = typeof value === 'string' ? typed(value) : value;
      const is = typeof own === 'number';
      if (sign === '<>') return !is || tidy(own) !== plain;
      if (!is || (typeof value === 'string' && sign !== '=')) return false;
      const order = tidy(own) - plain;
      return sign === '='
        ? order === 0
        : sign === '<'
          ? order < 0
          : sign === '>'
            ? order > 0
            : sign === '<='
              ? order <= 0
              : order >= 0;
    };
  if (sign === '=' || sign === '<>') {
    const like = new RegExp(
      `^${words
        .split(/(~[*?~]|[*?])/)
        .map((part) =>
          part === '*' ? '.*' : part === '?' ? '.' : escaped(part.replace(/^~(?=[*?~]$)/, '')),
        )
        .join('')}$`,
      'is',
    );
    const same = (value: Cell) =>
      words === ''
        ? value === null || value === ''
        : typeof value === 'string' && !isError(value) && like.test(value);
    return (value) => same(value) === (sign === '=');
  }
  return (value) => {
    if (typeof value !== 'string' || isError(value)) return false;
    const order = compare(value, words);
    return sign === '<'
      ? order < 0
      : sign === '>'
        ? order > 0
        : sign === '<='
          ? order <= 0
          : order >= 0;
  };
}

function sum(all: number[]): number {
  const known = sums.get(all);
  if (known !== undefined) return known;
  const total = tidy(all.reduce((before, one) => before + one, 0));
  sums.set(all, total);
  return total;
}
const average = (numbers: number[]) =>
  numbers.length ? tidy(sum(numbers) / numbers.length) : fail('#DIV/0!');
function rounded(value: number, digits: number, how: (value: number) => number): number {
  const factor = 10 ** digits;
  return tidy((Math.sign(value) * how(tidy(Math.abs(value) * factor))) / factor);
}
const TOTALS: Record<number, (values: Result[]) => Cell> = {
  1: (values) => average(numbersIn(values)),
  2: (values) => numbersIn(values).length,
  3: (values) =>
    values.flatMap((value) => cellsIn(value).flat()).filter((cell) => cell !== null).length,
  4: (values) => Math.max(...numbersIn(values)),
  5: (values) => Math.min(...numbersIn(values)),
  9: (values) => sum(numbersIn(values)),
};

/** The cells of `from` whose rows meet all the pairs of range and condition. */
function matching(from: Result, pairs: Result[]): Cell[] {
  const cells = cellsIn(from).flat();
  const tests: [Cell[], (value: Cell) => boolean][] = [];
  for (let i = 0; i + 1 < pairs.length; i += 2)
    tests.push([cellsIn(pairs[i]).flat(), meets(single(pairs[i + 1]))]);
  return cells.filter((_, i) => tests.every(([values, is]) => is(values[i] ?? null)));
}

/** Functions that get their arguments worked out. */
const FUNCTIONS: Record<string, (args: Result[]) => Result> = {
  SUM: (args) => sum(numbersIn(args)),
  PRODUCT: (args) => tidy(numbersIn(args).reduce((all, one) => all * one, 1)),
  AVERAGE: (args) => average(numbersIn(args)),
  MIN: (args) => Math.min(...numbersIn(args), ...(numbersIn(args).length ? [] : [0])),
  MAX: (args) => Math.max(...numbersIn(args), ...(numbersIn(args).length ? [] : [0])),
  COUNT: (args) =>
    args.flatMap((arg) => cellsIn(arg).flat()).filter((cell) => typeof cell === 'number').length,
  COUNTA: (args) =>
    args.flatMap((arg) => cellsIn(arg).flat()).filter((cell) => cell !== null).length,
  COUNTBLANK: ([from]) => {
    const { cells, area } = from as { cells: Matrix; area?: Area };
    const filled = cells.flat().filter((cell) => cell !== null && cell !== '').length;
    return (area ? sizeOf(area) : cells.flat().length) - filled;
  },
  MEDIAN: (args) => {
    const all = [...numbersIn(args)].sort((a, b) => a - b);
    if (!all.length) return fail('#NUM!');
    const middle = all.length >> 1;
    return all.length % 2 ? all[middle] : tidy((all[middle - 1] + all[middle]) / 2);
  },
  LARGE: ([from, k]) =>
    [...numbersIn([from])].sort((a, b) => b - a)[number(single(k)) - 1] ?? fail('#NUM!'),
  SMALL: ([from, k]) =>
    [...numbersIn([from])].sort((a, b) => a - b)[number(single(k)) - 1] ?? fail('#NUM!'),
  RANK: ([value, from, order]) => {
    const all = numbersIn([from]);
    const own = number(single(value));
    if (!all.includes(own)) return fail('#N/A');
    const up = order !== undefined && number(single(order)) !== 0;
    return all.filter((one) => (up ? one < own : one > own)).length + 1;
  },
  SUBTOTAL: ([code, ...values]) =>
    (
      TOTALS[number(single(code)) % 100] ??
      (() => {
        throw new Unknown();
      })
    )(values),
  ROUND: ([value, digits]) => rounded(number(single(value)), number(single(digits)), Math.round),
  ROUNDUP: ([value, digits]) => rounded(number(single(value)), number(single(digits)), Math.ceil),
  ROUNDDOWN: ([value, digits]) =>
    rounded(number(single(value)), number(single(digits)), Math.floor),
  INT: ([value]) => Math.floor(number(single(value))),
  ABS: ([value]) => Math.abs(number(single(value))),
  SQRT: ([value]) =>
    number(single(value)) < 0 ? fail('#NUM!') : tidy(Math.sqrt(number(single(value)))),
  POWER: ([value, power]) => both('^', single(value), single(power)),
  MOD: ([value, by]) => {
    const [one, other] = [number(single(value)), number(single(by))];
    return other === 0 ? fail('#DIV/0!') : tidy(one - other * Math.floor(one / other));
  },
  SUMPRODUCT: (args) => {
    const parts = args.map((arg) => cellsIn(arg).flat());
    if (parts.some(({ length }) => length !== parts[0].length)) return fail('#VALUE!');
    return sum(
      parts[0].map((_, i) =>
        parts.reduce((all, part) => {
          if (isError(part[i])) return fail(part[i] as string);
          return all * (typeof part[i] === 'number' ? (part[i] as number) : 0);
        }, 1),
      ),
    );
  },
  SUMIF: ([range, condition, from]) =>
    sum(numbersIn([{ cells: [matching(from ?? range, [range, condition])] }])),
  SUMIFS: ([from, ...pairs]) => sum(numbersIn([{ cells: [matching(from, pairs)] }])),
  COUNTIF: ([range, condition]) => matching(range, [range, condition]).length,
  COUNTIFS: (pairs) => matching(pairs[0], pairs).length,
  AVERAGEIF: ([range, condition, from]) =>
    average(numbersIn([{ cells: [matching(from ?? range, [range, condition])] }])),
  AVERAGEIFS: ([from, ...pairs]) => average(numbersIn([{ cells: [matching(from, pairs)] }])),
  MAXIFS: ([from, ...pairs]) => Math.max(0, ...numbersIn([{ cells: [matching(from, pairs)] }])),
  MINIFS: ([from, ...pairs]) => {
    const all = numbersIn([{ cells: [matching(from, pairs)] }]);
    return all.length ? Math.min(...all) : 0;
  },
  AND: (args) =>
    args.flatMap((arg) => cellsIn(arg).flat()).every((cell) => cell === null || truth(cell)),
  OR: (args) =>
    args.flatMap((arg) => cellsIn(arg).flat()).some((cell) => cell !== null && truth(cell)),
  NOT: ([value]) => !truth(single(value)),
  TRUE: () => true,
  FALSE: () => false,
  NA: () => fail('#N/A'),
  ISBLANK: ([value]) => single(value) === null,
  ISNUMBER: ([value]) => typeof single(value) === 'number',
  ISTEXT: ([value]) => typeof single(value) === 'string',
  VLOOKUP: ([key, table, column, near]) => {
    if (near === undefined || truth(single(near))) throw new Unknown();
    const own = single(key);
    const row = cellsIn(table).find(([first]) => first !== null && compare(first, own) === 0);
    if (!row) return fail('#N/A');
    return (
      row[number(single(column)) - 1] ??
      (number(single(column)) > row.length ? fail('#REF!') : null)
    );
  },
  MATCH: ([key, from, near]) => {
    if (near === undefined || number(single(near)) !== 0) throw new Unknown();
    const own = single(key);
    const at = cellsIn(from)
      .flat()
      .findIndex((cell) => cell !== null && compare(cell, own) === 0);
    return at < 0 ? fail('#N/A') : at + 1;
  },
  INDEX: ([from, row, column]) => {
    const cells = cellsIn(from);
    const [r, c] = [
      number(single(row ?? 1)),
      column === undefined ? undefined : number(single(column)),
    ];
    if (r === 0 || c === 0) throw new Unknown();
    // A single row is counted along.
    const [down, along] = c === undefined && cells.length === 1 ? [1, r] : [r, c ?? 1];
    return cells[down - 1]?.[along - 1] === undefined ? fail('#REF!') : cells[down - 1][along - 1];
  },
  XLOOKUP: ([key, from, to, none, mode]) => {
    if (mode !== undefined) throw new Unknown();
    const own = single(key);
    const at = cellsIn(from)
      .flat()
      .findIndex((cell) => cell !== null && compare(cell, own) === 0);
    if (at < 0) return none === undefined ? fail('#N/A') : single(none);
    return cellsIn(to).flat()[at] ?? null;
  },
  CONCATENATE: (args) => args.map((arg) => text(single(arg))).join(''),
  CONCAT: (args) =>
    args
      .flatMap((arg) => cellsIn(arg).flat())
      .map(text)
      .join(''),
  TEXTJOIN: ([between, skip, ...args]) =>
    args
      .flatMap((arg) => cellsIn(arg).flat())
      .map(text)
      .filter((one) => one || !truth(single(skip)))
      .join(text(single(between))),
  LEFT: ([value, count]) =>
    text(single(value)).slice(0, count === undefined ? 1 : number(single(count))),
  RIGHT: ([value, count]) => {
    const [all, n] = [text(single(value)), count === undefined ? 1 : number(single(count))];
    return n ? all.slice(-n) : '';
  },
  MID: ([value, from, count]) =>
    text(single(value)).substr(number(single(from)) - 1, number(single(count))),
  LEN: ([value]) => text(single(value)).length,
  TRIM: ([value]) => text(single(value)).trim().replace(/ +/g, ' '),
  UPPER: ([value]) => text(single(value)).toUpperCase(),
  LOWER: ([value]) => text(single(value)).toLowerCase(),
  PROPER: ([value]) =>
    text(single(value))
      .toLowerCase()
      .replace(
        /(^|[^\p{L}])(\p{L})/gu,
        (_all, before: string, letter: string) => before + letter.toUpperCase(),
      ),
  SUBSTITUTE: ([value, from, to, which]) => {
    if (which !== undefined) throw new Unknown();
    const old = text(single(from));
    return old
      ? text(single(value))
          .split(old)
          .join(text(single(to)))
      : text(single(value));
  },
  FIND: ([part, value]) => text(single(value)).indexOf(text(single(part))) + 1 || fail('#VALUE!'),
  SEARCH: ([part, value]) =>
    text(single(value))
      .toLowerCase()
      .indexOf(text(single(part)).toLowerCase()) + 1 || fail('#VALUE!'),
  EXACT: ([one, other]) => text(single(one)) === text(single(other)),
  REPLACE: ([value, from, count, by]) => {
    const [all, start] = [text(single(value)), number(single(from)) - 1];
    return all.slice(0, start) + text(single(by)) + all.slice(start + number(single(count)));
  },
  VALUE: ([value]) => number(text(single(value))),
  DATEVALUE: ([value]) => {
    const found = dateIn(text(single(value)));
    // Which part is the day depends on the country.
    if (found && !('value' in found)) throw new Unknown();
    return found ? found.value : fail('#VALUE!');
  },
  TEXT: ([value, format]) => {
    const own = single(value);
    if (typeof own !== 'number') return text(own);
    return (
      shownAs(own, text(single(format))) ??
      (() => {
        throw new Unknown();
      })()
    );
  },
  DATE: ([year, month, day]) =>
    fromParts(number(single(year)), number(single(month)), number(single(day))),
  YEAR: ([value]) => partsOf(number(single(value))).year,
  MONTH: ([value]) => partsOf(number(single(value))).month,
  DAY: ([value]) => partsOf(number(single(value))).day,
  WEEKDAY: ([value, type]) => {
    if (type !== undefined && ![1, 2].includes(number(single(type)))) throw new Unknown();
    const day = (Math.floor(number(single(value))) - 1) % 7;
    return type !== undefined && number(single(type)) === 2 ? ((day + 6) % 7) + 1 : day + 1;
  },
  EDATE: ([value, months]) => {
    const { year, month, day } = partsOf(number(single(value)));
    const to = month + number(single(months));
    return fromParts(year, to, Math.min(day, partsOf(fromParts(year, to + 1, 0)).day));
  },
  EOMONTH: ([value, months]) => {
    const { year, month } = partsOf(number(single(value)));
    return fromParts(year, month + number(single(months)) + 1, 0);
  },
  TODAY: () => today(),
  NOW: () => {
    const now = new Date();
    return today() + (now.getHours() * 60 + now.getMinutes()) / 1440;
  },
  DAYS: ([end, start]) => Math.floor(number(single(end))) - Math.floor(number(single(start))),
  DATEDIF: ([start, end, unit]) => {
    const [from, to] = [start, end].map((one) => Math.floor(number(single(one))));
    if (from > to) return fail('#NUM!');
    const [one, other] = [partsOf(from), partsOf(to)];
    const months =
      (other.year - one.year) * 12 + other.month - one.month - (other.day < one.day ? 1 : 0);
    switch (text(single(unit)).toLowerCase()) {
      case 'd':
        return to - from;
      case 'm':
        return months;
      case 'y':
        return Math.floor(months / 12);
      default:
        throw new Unknown();
    }
  },
  NETWORKDAYS: ([start, end, free]) => {
    if (free !== undefined) throw new Unknown();
    const [from, to] = [start, end].map((one) => Math.floor(number(single(one))));
    return from <= to ? workdays(from, to) : -workdays(to, from);
  },
  WORKDAY: ([start, days, free]) => {
    if (free !== undefined) throw new Unknown();
    let day = Math.floor(number(single(start)));
    const count = Math.trunc(number(single(days)));
    if (Math.abs(count) > 10_000) throw new Unknown();
    for (let left = Math.abs(count); left > 0;) {
      day += Math.sign(count);
      if (isWorkday(day)) left--;
    }
    return day;
  },
  TRUNC: ([value, digits]) => rounded(number(single(value)), digitsIn(digits), Math.floor),
  SIGN: ([value]) => Math.sign(number(single(value))),
  MROUND: ([value, step]) => {
    const [own, by] = [number(single(value)), number(single(step))];
    if (own * by < 0) return fail('#NUM!');
    return by ? tidy(Math.round(tidy(own / by)) * by) : 0;
  },
  CEILING: ([value, step]) => stepped(value, step, Math.ceil),
  FLOOR: ([value, step]) => stepped(value, step, Math.floor),
  STDEV: (args) => spread(args, 1),
  'STDEV.S': (args) => spread(args, 1),
  STDEVP: (args) => spread(args, 0),
  'STDEV.P': (args) => spread(args, 0),
  PMT: ([rate, count, now, later]) => {
    const [r, n, pv] = [rate, count, now].map((one) => number(single(one)));
    const fv = later === undefined ? 0 : number(single(later));
    if (!n) return fail('#NUM!');
    if (!r) return tidy(-(pv + fv) / n);
    const grown = (1 + r) ** n;
    return tidy((-r * (pv * grown + fv)) / (grown - 1));
  },
};
const digitsIn = (value: Result | undefined) => (value === undefined ? 0 : number(single(value)));
const today = () => {
  const now = new Date();
  return fromParts(now.getFullYear(), now.getMonth() + 1, now.getDate());
};
/** Monday to Friday. The day 1 was a Sunday. */
const isWorkday = (day: number) => ![0, 1].includes(day % 7);
function workdays(from: number, to: number): number {
  const weeks = Math.floor((to - from + 1) / 7);
  let count = weeks * 5;
  for (let day = from + weeks * 7; day <= to; day++) if (isWorkday(day)) count++;
  return count;
}
function stepped(value: Result, step: Result | undefined, how: (value: number) => number) {
  const [own, by] = [number(single(value)), step === undefined ? 1 : number(single(step))];
  return by === 0 ? 0 : tidy(how(tidy(own / by)) * by);
}
/** The standard deviation, of a sample (1) or of all there is (0). */
function spread(args: Result[], sample: number): number {
  const all = numbersIn(args);
  if (all.length <= sample) return fail('#DIV/0!');
  const middle = sum(all) / all.length;
  const squares = all.reduce((before, one) => before + (one - middle) ** 2, 0);
  return tidy(Math.sqrt(squares / (all.length - sample)));
}

function call(name: string, args: (Node | undefined)[], book: Sheets): Result {
  const value = (node?: Node) => (node ? work(node, book) : null);
  /** The error that something ends with, if it does. */
  const errorOf = (node?: Node): string | undefined => {
    try {
      const result = value(node);
      const cell = isRange(result) ? single(result) : result;
      return isError(cell) ? cell : undefined;
    } catch (error) {
      const { code } = error as { code?: string };
      if (isError(code)) return code;
      throw error;
    }
  };
  // These don't look at all of their arguments, or not at their errors, or only at where they are.
  switch (name) {
    case 'ROW':
    case 'COLUMN': {
      const own = args[0]?.kind === 'area' ? args[0].area : undefined;
      if (args[0] && !own) throw new Unknown();
      return name === 'ROW' ? (own?.top ?? here.row) : (own?.left ?? here.column);
    }
    case 'ROWS':
    case 'COLUMNS': {
      const own = args[0]?.kind === 'area' ? args[0].area : undefined;
      if (!own) throw new Unknown();
      return name === 'ROWS' ? own.bottom - own.top + 1 : own.right - own.left + 1;
    }
    case 'IF':
      return truth(single(value(args[0])))
        ? (value(args[1]) ?? 0)
        : args.length > 2
          ? (value(args[2]) ?? 0)
          : false;
    case 'IFS':
      for (let i = 0; i + 1 < args.length; i += 2)
        if (truth(single(value(args[i])))) return value(args[i + 1]);
      return fail('#N/A');
    case 'IFERROR':
      return errorOf(args[0]) ? value(args[1]) : value(args[0]);
    case 'IFNA':
      return errorOf(args[0]) === '#N/A' ? value(args[1]) : value(args[0]);
    case 'ISERROR':
      return errorOf(args[0]) !== undefined;
    case 'ISNA':
      return errorOf(args[0]) === '#N/A';
    case 'CHOOSE': {
      const chosen = args[number(single(value(args[0])))];
      return chosen ? value(chosen) : fail('#VALUE!');
    }
    case 'SWITCH': {
      const own = single(value(args[0]));
      let i = 1;
      for (; i + 1 < args.length; i += 2)
        if (compare(single(value(args[i])), own) === 0) return value(args[i + 1]);
      return i < args.length ? value(args[i]) : fail('#N/A');
    }
  }
  const run = Object.prototype.hasOwnProperty.call(FUNCTIONS, name) ? FUNCTIONS[name] : undefined;
  if (!run) throw new Unknown();
  return run(args.map(value));
}
