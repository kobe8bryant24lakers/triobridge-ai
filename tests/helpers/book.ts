import { resolveChanges, type Resolved } from '../../src/agent/book/changes';
import { readBook } from '../../src/agent/book/read';
import { memoryWorkbook, type MemorySheet, type MemoryWorkbook } from '../../src/workbook/memory';
import type { Cell, CellsRead, Entry } from '../../src/workbook/types';

export type SheetsGiven = Record<
  string,
  Entry[][] | (Omit<MemorySheet, 'name' | 'cells'> & { cells: Entry[][] })
>;
/** A workbook in memory with these sheets. */
export const bookWith = (sheets: SheetsGiven): MemoryWorkbook =>
  memoryWorkbook(
    Object.entries(sheets).map(([name, own]) =>
      Array.isArray(own) ? { name, cells: own } : { name, ...own },
    ),
  );
/** The rows of a table, from its first cell on. */
export const rows = (count: number, row: (i: number) => Entry[]): Entry[][] =>
  Array.from({ length: count }, (_, i) => row(i));

export function cellsOf(book: MemoryWorkbook, address: string): CellsRead {
  const at = address.lastIndexOf('!');
  const sheet = at < 0 ? book.sheets[0].name : address.slice(0, at).replace(/^'|'$/g, '');
  return book.carryOut([{ do: 'cells', sheet, range: address.slice(at + 1) }])[0] as CellsRead;
}
/** What the cells show, and what stands in them: formulas as such. */
export const shown = (book: MemoryWorkbook, address: string): Cell[][] =>
  cellsOf(book, address).values;
export function written(book: MemoryWorkbook, address: string): Cell[][] {
  const { values, formulas } = cellsOf(book, address);
  const all = values.map((row) => [...row]);
  for (const [row, column, formula] of formulas) all[row][column] = formula;
  return all;
}

type Options = Parameters<typeof resolveChanges>[2];
/** What the model asks for, worked out on a workbook. */
export async function asked(
  book: MemoryWorkbook,
  operations: unknown,
  options?: Options,
): Promise<Resolved> {
  return resolveChanges(operations, await readBook(book, { words: '' }), options);
}
/** The same, and done. What can't be made fails the test, unless `refusals` says so. */
export async function change(
  book: MemoryWorkbook,
  operations: unknown,
  options?: Options & { refusals?: boolean },
): Promise<Resolved> {
  const { refusals, ...rest } = options ?? {};
  const resolved = await asked(book, operations, rest);
  if (resolved.refused.length && !refusals) throw new Error(resolved.refused.join('\n'));
  for (const { steps } of resolved.changes) book.carryOut(steps);
  return resolved;
}

/** All there is to a workbook, to hold one state against another. */
export function stateOf(book: MemoryWorkbook) {
  return book.sheets.map((sheet) => ({
    name: sheet.name,
    // A cell that was touched and has nothing in it is like one that never was.
    cells: [...sheet.cells]
      .map(([at, { value, formula, look }]) => {
        const { lines, ...rest } = look;
        const own = Object.entries({ ...rest, ...(Object.keys(lines ?? {}).length && { lines }) });
        const looks = own.filter(([key, one]) => PLAIN[key] !== one).sort();
        return [at, formula ?? value, looks] as const;
      })
      .filter(([, entry, looks]) => entry !== null || looks.length)
      .sort(([one], [other]) => one - other),
    tables: sheet.tables.map(({ name, area }) => [name, area]),
    charts: sheet.charts.map(({ name }) => name),
    rules: sheet.rules.map(({ range, rule }) => [range, rule]),
    options: sheet.options,
    widths: [...sheet.widths].filter(([, width]) => width !== 8).sort(([a], [b]) => a - b),
    frozen: sheet.frozen,
    filter: sheet.filter?.range,
  }));
}
const PLAIN: Record<string, unknown> = {
  ...{ number: 'General', bold: false, italic: false, underline: false, color: '#000000' },
  ...{ fill: 'none', size: 11, font: 'Aptos Narrow', align: 'general', wrap: false },
};
