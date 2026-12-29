import { parseFormula } from '../../core/output';
import { malformed } from '../../workbook/calc';
import type { BlockInfo, Column } from '../../workbook/profile';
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
 * Whether a function takes a whole column as its argument at a place, counted from 0, when it has
 * so many. SUM(Q1, Q2) adds up two cells of a row, and SUM(Q1) a column.
 */
function takesColumn(name: string, at: number, of: number): boolean {
  if (
    /^(?:SUM|AVERAGE|MAX|MIN|COUNTA?|COUNTBLANK|MEDIAN|PRODUCT|(?:STDEV|VAR)(?:\.?[SP])?)$/.test(
      name,
    )
  )
    return of === 1;
  if (/^(?:SUM|AVERAGE|MAX|MIN)IFS$/.test(name)) return at === 0 || at % 2 === 1;
  if (name === 'COUNTIFS') return at % 2 === 0;
  if (/^(?:SUM|AVERAGE)IF$/.test(name)) return at !== 1;
  if (/^(?:RANK(?:\.\w+)?|MATCH)$/.test(name)) return at === 1;
  if (/^(?:X?LOOKUP|SUBTOTAL|AGGREGATE)$/.test(name)) return at > 0;
  return /^(?:COUNTIF|INDEX|LARGE|SMALL|(?:PERCENTILE|QUARTILE|PERCENTRANK)(?:\.\w+)?|SUMPRODUCT)$/.test(
    name,
  )
    ? at === 0 || name === 'SUMPRODUCT'
    : false;
}
/** Whether a part of a formula is all of an argument for which a function takes many cells. */
function isColumn(formula: string, from: number, to: number): boolean {
  const calls: { name: string; commas: number[]; open: number }[] = [];
  let own: (typeof calls)[number] | undefined;
  const parts =
    /"[^"]*"|'(?:[^']|'')+'!|\[[^[\]]*(?:\[[^\]]*\])*[^[\]]*\]|([A-Z][A-Z0-9.]*)?\s*(\()|(\))|(,)/gi;
  for (let part = parts.exec(formula); part; part = parts.exec(formula)) {
    const [, name = '', opens, closes, comma] = part;
    const at = part.index + part[0].length - 1;
    if (opens) calls.push({ name: name.toUpperCase(), commas: [], open: at });
    else if (comma) calls[calls.length - 1]?.commas.push(at);
    else if (closes) {
      const call = calls.pop();
      if (!call || call.open > from || at < to) continue;
      // The innermost call around it is the first one that closes after it.
      own = { ...call, commas: [...call.commas, at] };
      break;
    }
  }
  if (!own) return false;
  const at = own.commas.findIndex((comma) => comma >= to);
  const start = at ? own.commas[at - 1] : own.open;
  const alone = formula.slice(start + 1, own.commas[at]).trim() === formula.slice(from, to).trim();
  return alone && takesColumn(own.name, at, own.commas.length);
}

/**
 * A formula in which columns stand by their names, [Revenue] or just Revenue, with the cells of a
 * row of the block instead, or with the whole column where a function takes many cells. In a rule
 * for several columns the names mean the same column everywhere.
 */
export function withCells(
  formula: string,
  { columns, body }: Pick<BlockInfo, 'body'> & { columns: Pick<Column, 'name' | 'column'>[] },
  row: number,
  { fixed = false } = {},
): string {
  const names = columns
    .filter(({ name }) => name)
    .map(({ name, column }) => ({ name: name.trim().toLowerCase(), letter: columnName(column) }))
    .sort((a, b) => b.name.length - a.name.length);
  const cellOf = (name: string, from: number, to: number, text: string) => {
    const letter = names.find((one) => one.name === name.trim().toLowerCase())?.letter;
    if (!letter) return undefined;
    return isColumn(text, from, to)
      ? `$${letter}$${body.top}:$${letter}$${body.bottom}`
      : `${fixed ? '$' : ''}${letter}${row}`;
  };
  const bracketed = formula.replace(
    /(?:[\p{L}_][\p{L}\p{N}_.]*)?\[(@?)\[?([^[\]]+)\]?\]/gu,
    (all, sign: string, name: string, from: number) =>
      // With the sign it is always the cell of the row.
      (sign || name.startsWith('@')
        ? cellOf(name.replace(/^@/, ''), 0, 0, '')
        : cellOf(name, from, from + all.length, formula)) ?? all,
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
    return cellOf(one, at, at + one.length, bracketed) ?? one;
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
