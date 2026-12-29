import { extractFigures } from '../../core/figures';
import { numberIn } from '../../workbook/numbers';
import type { Cell } from '../../workbook/types';
import type { BookChange } from './changes';
import type { BookRead } from './read';

// Whether figures in an answer or in new cells are from somewhere. A model that adds up a hundred
// numbers in its head gets them wrong, and one that fills in a table may make them up.

/** 15 万 is 150,000, 1.2M is 1,200,000, and 12% is 0.12. */
const UNITS = [1, 1e3, 1e4, 1e6, 1e8, 1e9, 0.01];
const isSmall = (value: number) => Number.isInteger(value) && value <= 12;
const isYear = (value: number) => Number.isInteger(value) && value >= 1900 && value <= 2100;
/** Whether a figure as it is written can be this value, rounded or in a larger unit. */
function stands(key: string, exact: number): boolean {
  const value = Number(key);
  const step = 0.501 / 10 ** (key.split('.')[1]?.length ?? 0);
  return UNITS.some((unit) => {
    const off = Math.abs(value - Math.abs(exact) / unit);
    // A small one that is rounded could be nearly anything.
    return off <= (value >= 10 ? step : Math.min(step, 0.051));
  });
}
/** All numbers of the workbook, those in texts too: “24”, “1,200” or “12 pcs”. */
export function numbersIn(read: BookRead): Set<number> {
  const found = new Set<number>();
  for (const grid of read.grids.values()) {
    const { top, left, bottom, right } = grid.area;
    for (let row = top; row <= bottom; row++)
      for (let column = left; column <= right; column++) {
        const value = grid.value(row, column);
        if (typeof value === 'number') found.add(Number(value.toPrecision(12)));
        else if (typeof value === 'string' && /\d/.test(value)) {
          const own = numberIn(value)?.value;
          if (own !== undefined) found.add(own);
          else for (const { key } of extractFigures(value)) found.add(Number(key));
        }
      }
  }
  return found;
}

/**
 * Figures in an answer that nothing accounts for: neither a cell nor what the model was shown or
 * told, nor a sum, difference or share of two figures that belong to the answer.
 */
export function unfounded(say: string, told: string[], read: BookRead): string[] {
  const given = new Set([
    ...numbersIn(read),
    ...told.flatMap((text) => extractFigures(text).map(({ key }) => Number(key))),
  ]);
  const all = [...given];
  const figures = extractFigures(say).filter(({ key }) => {
    const value = Number(key);
    return !isSmall(value) && !isYear(value);
  });
  const exactOf = (key: string) => all.filter((one) => stands(key, one)).slice(0, 20);
  const known = figures.map(({ key }) => exactOf(key));
  const own = known.flat();
  return figures.flatMap(({ key, shown }, i) => {
    if (known[i].length) return [];
    const share = /[%％]$/.test(shown);
    const from = own.some((a) =>
      own.some(
        (b) =>
          (share && b !== 0 && (stands(key, (a / b) * 100) || stands(key, ((a - b) / b) * 100))) ||
          (!share && (stands(key, a - b) || stands(key, a + b) || (b !== 0 && stands(key, a / b)))),
      ),
    );
    return from ? [] : [shown];
  });
}

/** What a change writes, as its steps say it. */
const writtenBy = ({ steps }: BookChange): Cell[] =>
  steps.flatMap((step) => (step.do === 'write' ? step.cells.flat() : []));
/**
 * Numbers that changes write into tables of the person’s, and that are from nowhere. On a new sheet
 * they count unless they may be `examples`.
 */
export function unheardNumbers(
  changes: BookChange[],
  told: string[],
  read: BookRead,
  { examples = true } = {},
): string[] {
  const entries = changes.flatMap((change) => {
    if (change.kind === 'set' || change.kind === 'rows' || change.kind === 'total')
      return change.entries.flat();
    const isNew = change.kind === 'sheet' && !examples;
    return isNew || (change.kind === 'column' && !change.formula) ? writtenBy(change) : [];
  });
  return unheard(entries, told, read);
}
/** Whether new sheets have numbers that only the person can know: they stand for the real ones. */
export const hasExamples = (changes: BookChange[], told: string[], read: BookRead): boolean =>
  unheard(
    changes.flatMap((change) => (change.kind === 'sheet' ? writtenBy(change) : [])),
    told,
    read,
  ).length > 0;
function unheard(entries: Cell[], told: string[], read: BookRead): string[] {
  const numbers = entries.filter((one): one is number => typeof one === 'number');
  if (!numbers.length) return [];
  const known = [
    ...numbersIn(read),
    ...told.flatMap((text) => extractFigures(text).map(({ key }) => Number(key))),
  ];
  const all = new Set(known.map((one) => Number(Math.abs(one).toPrecision(10))));
  const isKnown = (value: number) =>
    isSmall(Math.abs(value)) ||
    isYear(value) ||
    // Dates are days counted from 1900, and nobody makes them up.
    (Number.isInteger(value) && value > 36_000 && value < 62_000) ||
    UNITS.some((unit) => all.has(Number((Math.abs(value) / unit).toPrecision(10))));
  return [...new Set(numbers.filter((one) => !isKnown(one)))].map((one) =>
    String(Number(one.toPrecision(10))),
  );
}
