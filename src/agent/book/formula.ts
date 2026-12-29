import { parseFormula } from '../../core/output';
import { malformed, wrongArguments } from '../../workbook/calc';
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
  sheetPrefix,
  sizeOf,
  withSheets,
  type Area,
  type Shift,
} from '../../workbook/refs';
import { columnNamed } from '../../workbook/query';
import { noColumn, refuse, type Desk } from './changes';
import { sheetNamed } from './read';

/** Signs that a model may use as Excel knows them: full-width ones, and == of other languages. */
const ascii = (formula: string) =>
  formula.replace(/"[^"]*"|==|[＝（），；：＋－＊／＜＞％＆！]/g, (one) =>
    one.startsWith('"')
      ? one
      : one === '=='
        ? '='
        : String.fromCharCode(one.charCodeAt(0) - 0xfee0),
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

/** A name in brackets, with that of its table or without: Sales[Revenue], 'By month'[@Amount]. */
const NAMED = /"[^"]*"|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)?\[(@?)\[?(@?)([^[\]]+)\]?\]/gu;
const unquoted = (name: string) => name.replace(/^'|'$/g, '').replace(/''/g, "'");
/** Sales!Revenue, which is the column in a range, as Sales[Revenue]. */
function inBrackets({ read }: Desk, formula: string): string {
  const { info, blocks } = read;
  const sheets = /"[^"]*"|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/gu;
  let text = '';
  let from = 0;
  for (let part = sheets.exec(formula); part; part = sheets.exec(formula)) {
    const [, before] = part;
    const sheet = before && sheetNamed(info, unquoted(before))?.name;
    const rest = formula.slice(sheets.lastIndex);
    // Cells, an error, or a name that the workbook gives them.
    if (!sheet || /^(?:\$?[A-Z]{1,3}\$?\d|\$?[A-Z]{1,3}:|\$?\d|#)/i.test(rest)) continue;
    const isWhole = (name: string) =>
      rest.toLowerCase().startsWith(name.toLowerCase()) &&
      !/^[\p{L}\p{N}_.(!]/u.test(rest.slice(name.length));
    if (info.names?.some(({ name }) => isWhole(name.replace(/^.*!/, '')))) continue;
    const columns = (blocks.get(sheet) ?? []).flatMap((block) =>
      block.columns.flatMap(({ name }) => name.trim() || []),
    );
    const name =
      columns.sort((a, b) => b.length - a.length).find(isWhole) ??
      /^[\p{L}_][\p{L}\p{N}_.]*(?![\p{L}\p{N}_.(!])/u.exec(rest)?.[0];
    if (!name) continue;
    text += `${formula.slice(from, part.index)}${before}[${name}]`;
    from = sheets.lastIndex + name.length;
    sheets.lastIndex = from;
  }
  return text + formula.slice(from);
}
/** The table of a sheet that names without another word are about: the largest one. */
const mainOf = ({ read }: Desk, sheet: string): BlockInfo | undefined =>
  [...(read.blocks.get(sheet) ?? [])].sort((a, b) => sizeOf(b.area) - sizeOf(a.area))[0];
/**
 * Columns of other tables than `own`, the one that a formula is about. Sales[Revenue] is one of a
 * native table, which Excel knows outside of rules, or of the table on the sheet Sales.
 */
function withOthers(
  desk: Desk,
  formula: string,
  own: BlockInfo | undefined,
  ofRule: boolean,
): string {
  const { info, blocks } = desk.read;
  const all = [...blocks.values()].flat();
  return inBrackets(desk, formula).replace(
    NAMED,
    (text, before: string | undefined, sign: string, again: string, name: string) => {
      if (!before || !name || name.startsWith('#')) return text;
      const called = unquoted(before);
      const native = all.find(({ table }) => table?.toLowerCase() === called.toLowerCase());
      const block = native ?? mainOf(desk, sheetNamed(info, called)?.name ?? '');
      if (!block) return text;
      if (block === own) return `[${sign || again}${name}]`;
      const column = columnNamed(block, name);
      if (column === undefined) return noColumn(desk, block, name);
      if (native && !ofRule) return text;
      if (sign || again)
        return refuse(`${text} is the cell of a row, and ${addressOf(block.area)} has other rows`);
      const letter = columnName(column);
      const { sheet, top, bottom } = block.body;
      return `${sheetPrefix(sheet)}$${letter}$${top}:$${letter}$${bottom}`;
    },
  );
}
const TOTAL = /^(?:(?:grand|sub)\s*)?totals?$|^(?:合计|总计|小计|总和|总额)$/i;
/** Refuses names in brackets that are nowhere: Excel would take none of them. */
function checkNames(desk: Desk, formula: string, place: Area) {
  if (/\[\s*#|\[\[/.test(formula)) return;
  const near =
    desk.read.blocks
      .get(place.sheet)
      ?.find(({ area }) => place.top >= area.top && place.top <= area.bottom) ??
    mainOf(desk, place.sheet);
  for (const [text, before, , , name] of formula.matchAll(NAMED)) {
    if (!name) continue;
    if (before) {
      const isTable = desk.read.info.sheets.some(({ tables }) =>
        tables.some((one) => one.name.toLowerCase() === before.toLowerCase()),
      );
      if (!isTable) refuse(`${text} is no column: there is no table “${before}”`);
    } else if (!near) refuse(`${text} is no column: there is no table on “${place.sheet}”`);
    else if (near.total && TOTAL.test(name)) {
      const about = referencesIn(formula, place.sheet).find(({ left }) =>
        near.columns.some(({ column, kind }) => column === left && kind === 'number'),
      );
      const own = near.columns.find(({ column }) => column === about?.left);
      const cell = `${columnName(own?.column ?? near.area.right)}$${near.total}`;
      refuse(
        `${text} is no column. The totals are in row ${near.total}: write ${cell}${own ? ` for the one of ${own.name}` : ''}`,
      );
    }
    // In a native table [@Amount] is a cell of its row.
    else if (!near.table || !contains(near.area, place) || !columnNamed(near, name))
      noColumn(desk, near, name);
  }
}
/** A formula with the cells for the names of columns, of the table it is about and of others. */
export const withNames = (
  desk: Desk,
  formula: string,
  block: BlockInfo,
  row: number,
  { fixed = false } = {},
): string => withCells(withOthers(desk, formula, block, fixed), block, row, { fixed });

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
  const letters = columns.map(({ column }) => columnName(column));
  const cellOf = (name: string, from: number, to: number, text: string) => {
    const plain = name.trim();
    const [, ranged] = /^\$?([A-Z]{1,3})\$?\d+:\$?\1\$?\d+$/i.exec(plain) ?? [];
    const letter =
      names.find((one) => one.name === plain.toLowerCase())?.letter ??
      // [C] and [C2:C9] are the column C, and [C2] is the cell.
      letters.find((one) => one === (ranged ?? plain).toUpperCase());
    if (!letter)
      return /^\$?[A-Z]{1,3}\$?\d+$/i.test(plain)
        ? plain.toUpperCase().replace(/^(?!\$)/, fixed ? '$' : '')
        : undefined;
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
    `"[^"]*"|\\[(?:[^[\\]]|\\[[^\\]]*\\])*\\]|'(?:[^']|'')+'!|[\\p{L}_][\\p{L}\\p{N}_.]*!|(?:${bare.map(({ name }) => escaped(name)).join('|')})`,
    'giu',
  );
  return bracketed.replace(any, (one, at: number) => {
    const [before, after] = [bracketed[at - 1] ?? '', bracketed[at + one.length] ?? ''];
    const inside = /[\p{L}\p{N}_.]/u;
    if (
      /^["'[]|!$/.test(one) ||
      before === '!' ||
      inside.test(before) ||
      inside.test(after) ||
      after === '('
    )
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
  return formulaFor(desk, withNames(desk, own, block, top), place);
}

/**
 * Checks a formula for a cell, and gives it as it is written there. That of a rule may look at the
 * cell it is for.
 */
export function formulaFor(desk: Desk, given: string, place: Area, ofRule = false): string {
  const { read } = desk;
  const text = withOthers(desk, given, undefined, ofRule);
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
  const wrong = wrongArguments(formula);
  if (wrong) return refuse(`${formula.slice(0, 200)} can’t be used: ${wrong}`);
  checkNames(desk, formula, place);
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
