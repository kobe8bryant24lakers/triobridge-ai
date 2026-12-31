import { columnName, columnsOf, parseArea, rowsOf, type Area } from './refs';
import type { Cell, CellsRead } from './types';

/** The cells of a sheet as they were read, by the rows and columns they have there. */
export class Grid {
  private readonly own: (string | undefined)[][];
  private readonly codes = new Map<number, { top: number; bottom: number; code: string }[]>();
  private readonly unknown: Set<string>;
  readonly formulas: number;

  constructor(
    /** What was read of the sheet. */
    readonly area: Area,
    private readonly read: CellsRead,
  ) {
    this.own = read.values.map(() => []);
    for (const [row, column, formula] of read.formulas) this.own[row][column] = formula;
    this.formulas = read.formulas.length;
    this.unknown = new Set(read.unknown?.map(([row, column]) => `${row},${column}`));
    for (const { range, code } of read.formats) {
      const area = parseArea(range, this.area.sheet)!;
      for (let column = area.left; column <= area.right; column++) {
        const all = this.codes.get(column) ?? [];
        all.push({ top: area.top, bottom: area.bottom, code });
        this.codes.set(column, all);
      }
    }
  }
  /** A sheet with nothing on it. */
  static empty(sheet: string): Grid {
    const area = { sheet, top: 1, left: 1, bottom: 1, right: 1 };
    return new Grid(area, { values: [[null]], formulas: [], formats: [] });
  }

  value(row: number, column: number): Cell {
    const { top, left } = this.area;
    const value = this.read.values[row - top]?.[column - left] ?? null;
    return value === '' ? null : value;
  }
  formula(row: number, column: number): string | undefined {
    return this.own[row - this.area.top]?.[column - this.area.left];
  }
  /** The code of a cell's number format. */
  format(row: number, column: number): string {
    return (
      this.codes.get(column)?.find(({ top, bottom }) => row >= top && row <= bottom)?.code ??
      'General'
    );
  }
  /** Whether any of its formulas couldn’t be worked out. */
  get hasUnknown(): boolean {
    return this.unknown.size > 0;
  }
  /** Whether it has a formula that couldn’t be worked out. */
  isUnknown(row: number, column: number): boolean {
    const { top, left } = this.area;
    return this.unknown.size > 0 && this.unknown.has(`${row - top},${column - left}`);
  }
  isEmpty(row: number, column: number): boolean {
    return this.value(row, column) === null && !this.formula(row, column);
  }
  /** Whether a word stands in one of its formulas as a name, which nothing else may tell of. */
  uses(word: string): boolean {
    const own = word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const name = new RegExp(`(?:^|[^\\p{L}\\p{N}_.])${own}(?![\\p{L}\\p{N}_.(!])`, 'iu');
    return this.read.formulas.some(([, , formula]) => name.test(formula.replace(/"[^"]*"/g, '""')));
  }
  /** Whether nothing stands in these cells, as far as was read. */
  isFree({ top, left, bottom, right }: Area): boolean {
    const { area } = this;
    for (let row = Math.max(top, area.top); row <= Math.min(bottom, area.bottom); row++)
      for (let column = Math.max(left, area.left); column <= Math.min(right, area.right); column++)
        if (!this.isEmpty(row, column)) return false;
    return true;
  }
  /** The same cells with other values in some of them, and the formats these need. */
  with(others: { row: number; column: number; value: Cell; code?: string }[]): Grid {
    const { top, left } = this.area;
    const values = this.read.values.map((row) => [...row]);
    for (const { row, column, value } of others) values[row - top][column - left] = value;
    const formats = others.flatMap(({ row, column, code }) =>
      code ? [{ range: `${columnName(column)}${row}`, code }] : [],
    );
    return new Grid(this.area, {
      ...this.read,
      values,
      formats: [...formats, ...this.read.formats],
    });
  }
  /** The same sheet with nothing but the cells that `seen` tells. */
  part(seen: (row: number, column: number) => boolean): Grid {
    const { top, left } = this.area;
    const { values, formulas, formats, unknown } = this.read;
    const isSeen = ([row, column]: [number, number, ...unknown[]]) =>
      seen(top + row, left + column);
    return new Grid(this.area, {
      values: values.map((row, r) =>
        row.map((value, c) => (seen(top + r, left + c) ? value : null)),
      ),
      formulas: formulas.filter(isSeen),
      formats,
      ...(unknown && { unknown: unknown.filter(isSeen) }),
    });
  }
  /** What is in some cells: the formula where there is one, and the value otherwise. */
  entries(area: Area): Cell[][] {
    return Array.from({ length: rowsOf(area) }, (_, r) =>
      Array.from(
        { length: columnsOf(area) },
        (_one, c) =>
          this.formula(area.top + r, area.left + c) ?? this.value(area.top + r, area.left + c),
      ),
    );
  }
}
