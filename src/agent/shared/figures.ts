// Which figures of new words are from nowhere.
import { extractFigures, figuresInWords } from '../../core/figures';
import type { Material } from '../../presentation/types';

/** 15 万 is 150,000, and 12% is 0.12. */
const UNITS = [10, 100, 1e3, 1e4, 1e6, 1e8, 1e-2, 1e-3, 1e-4, 1e-6];
export const inUnits = (value: number, given: number[]) =>
  given.some((a) => UNITS.some((by) => Math.abs(value - a * by) <= 1e-9 * value));

/** A table in parts whose figures belong together: its rows, and its columns. */
export const tableParts = (rows: unknown[][]): string[] => [
  ...rows.map((row) => row.join('\n')),
  ...(rows[0] ?? []).map((_, at) => rows.map((row) => row[at] ?? '').join('\n')),
];
/** What files say, in such parts: the lines of a text, and of a table its rows and columns. */
export const partsOf = (materials: Material[]): string[] =>
  materials.flatMap(({ text, tables }) => [
    ...text.split('\n'),
    ...tables.flatMap(({ headers, rows }) => tableParts([headers, ...rows])),
  ]);

/**
 * How far apart two figures of a source may stand to belong together: next to each other, or with
 * one between, as the revenue of two quarters with a cost. Of all the figures on a full slide,
 * some two make any share.
 */
const NEAR = 2;
/**
 * Figures in new words that are in none of the `sources`, and can't be worked out from two in one
 * of them either: as a share or a rate, a sum or a difference. A source is a slide, a message or a
 * part of a file. Small whole numbers count things on the slide. On a `slide` the two have to
 * stand close together; in a `talk` about it, where it is said what was worked out, they may be
 * any two. The figures of a chart or a table are `data`: they have to be given as they are.
 */
export function unknownFigures(
  words: string,
  sources: string[],
  where: 'slide' | 'talk' | 'data' = 'slide',
): string[] {
  const data = where === 'data';
  const near = where === 'talk' ? Infinity : NEAR;
  // Below ten, a number in words is mostly a place: the third quarter.
  const numbers = (text: string) => [
    ...extractFigures(text).map(({ key }) => Number(key)),
    ...figuresInWords(text)
      .map(Number)
      .filter((one) => one >= 10),
  ];
  const given = numbers(sources.join('\n'));
  const pairs = (data ? [] : sources).flatMap((source) => {
    const all = numbers(source);
    return all.flatMap((a, i) =>
      all.slice(Math.max(0, i - near), i + near + 1).map((b): [number, number] => [a, b]),
    );
  });
  return extractFigures(words)
    .filter(({ key, shown }) => {
      const value = Number(key);
      if (given.includes(value)) return false;
      if (inUnits(value, given)) return false;
      const share = /[%％]$/.test(shown);
      if (!data && !share && Number.isInteger(value) && value <= 10) return false;
      const step = 0.51 / 10 ** (key.split('.')[1]?.length ?? 0);
      const is = (exact: number) => Math.abs(value - Math.abs(exact)) <= step;
      return !pairs.some(([a, b]) =>
        share ? b !== 0 && (is((a / b) * 100) || is(((a - b) / b) * 100)) : is(a - b) || is(a + b),
      );
    })
    .map(({ shown }) => shown);
}
