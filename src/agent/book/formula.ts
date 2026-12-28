import { parseFormula } from '../../core/output';
import { malformed } from '../../workbook/calc';
import type { BlockInfo } from '../../workbook/profile';
import {
  addressOf,
  areaNow,
  columnName,
  contains,
  mapped,
  MOST_ROWS,
  parseArea,
  referencesIn,
  withSheets,
  type Area,
  type Shift,
} from '../../workbook/refs';
import { refuse, type Desk } from './changes';
import { sheetNamed } from './read';

/** Full-width signs, which a model that writes Chinese may use, as Excel knows them. */
const ascii = (formula: string) =>
  formula.replace(/"[^"]*"|[＝（），；：＋－＊／＜＞％＆！]/g, (one) =>
    one.startsWith('"') ? one : String.fromCharCode(one.charCodeAt(0) - 0xfee0),
  );

/** A formula on `sheet` once cells have come or gone. Those of `own` are new, and stay. */
export const around = (formula: string, sheet: string, shifts: Shift[], own?: Area): string =>
  shifts.length
    ? mapped(formula, sheet, (area) => (own && contains(own, area) ? area : areaNow(area, shifts)))
    : formula;
/** A formula as the model gives it, with the cells it means where they are by now. */
export const formulaIn = ({ shifts }: Desk, given: string, sheet: string, own?: Area): string =>
  around(ascii(given.trim()), sheet, shifts, own);

/**
 * A formula in which columns stand by their names, [Revenue] or just Revenue, with the cells of a
 * row of the block instead.
 */
export function withCells(formula: string, block: BlockInfo, row: number): string {
  const names = block.columns
    .filter(({ name }) => name)
    .map(({ name, column }) => ({ name: name.toLowerCase(), cell: `${columnName(column)}${row}` }))
    .sort((a, b) => b.name.length - a.name.length);
  const cellOf = (name: string) =>
    names.find((one) => one.name === name.trim().toLowerCase())?.cell;
  const bracketed = formula.replace(
    /(?:[\p{L}_][\p{L}\p{N}_.]*)?\[@?\[?([^[\]]+)\]?\]/gu,
    (all, name: string) => cellOf(name.replace(/^@/, '')) ?? all,
  );
  // Without brackets only what can’t be a number or a cell.
  const bare = names.filter(({ name }) => /\p{L}/u.test(name) && !parseArea(name, ''));
  if (!bare.length) return bracketed;
  const escaped = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const any = new RegExp(
    `"[^"]*"|'(?:[^']|'')+'!|[\\p{L}_][\\p{L}\\p{N}_.]*!|(?:${bare.map(({ name }) => escaped(name)).join('|')})`,
    'giu',
  );
  return bracketed.replace(any, (one, at: number) => {
    const [before, after] = [bracketed[at - 1] ?? '', bracketed[at + one.length] ?? ''];
    const inside = /[\p{L}\p{N}_.]/u;
    if (/^["']|!$/.test(one) || inside.test(before) || inside.test(after) || after === '(')
      return one;
    return cellOf(one) ?? one;
  });
}

/**
 * A formula for the cells of one row, checked. When all the cells it takes are in one other row, it
 * was written for that one: a new column’s for the first row, a new row’s for where it was thought
 * to come.
 */
export function rowFormula(desk: Desk, given: string, block: BlockInfo, place: Area): string {
  const { sheet, top } = place;
  const text = ascii(given.trim());
  const cells = referencesIn(text, sheet).filter((one) => one.sheet === sheet);
  const [first] = cells;
  const ofOne = first && cells.every((one) => one.top === first.top && one.bottom === first.top);
  const own =
    ofOne && !/\$\d/.test(text)
      ? mapped(text, sheet, (area) => {
          if (area.sheet !== sheet) return areaNow(area, desk.shifts);
          // Its columns may have moved.
          const now = areaNow({ ...area, top: 1, bottom: MOST_ROWS }, desk.shifts);
          return now && { ...now, top, bottom: top };
        })
      : formulaIn(desk, text, sheet, place);
  return formulaFor(desk, withCells(own, block, top), place);
}

/**
 * Checks a formula for a cell, and gives it as it is written there. That of a rule may look at the
 * cell it is for.
 */
export function formulaFor({ read }: Desk, text: string, place: Area, ofRule = false): string {
  let formula: string;
  try {
    formula = parseFormula(text);
  } catch {
    return refuse(
      `${text.slice(0, 200)} can’t be used: a formula begins with =, closes its brackets and quotes, and calls nothing outside the workbook`,
    );
  }
  if (malformed(formula))
    return refuse(`${formula.slice(0, 200)} isn’t a formula that Excel can read`);
  for (const area of referencesIn(formula, place.sheet)) {
    const sheet =
      area.sheet === place.sheet ? place.sheet : sheetNamed(read.info, area.sheet)?.name;
    if (!sheet)
      refuse(`${formula.slice(0, 200)} refers to a sheet “${area.sheet}”, which isn’t there`);
    if (!ofRule && contains({ ...area, sheet: sheet! }, place)) {
      const near = read.blocks
        .get(place.sheet)
        ?.find((block) => place.top >= block.area.top && place.top <= block.area.bottom);
      const heads = near?.columns.map(({ name, column }) => `${columnName(column)} ${name}`.trim());
      refuse(
        `${formula.slice(0, 200)} in ${addressOf(place, false)} would refer to its own cell${heads ? `. The columns are ${heads.join(', ')}` : ''}`,
      );
    }
  }
  // Excel asks for a file when a sheet’s name isn’t as it is written.
  return withSheets(formula, (name) => sheetNamed(read.info, name)?.name ?? name);
}
