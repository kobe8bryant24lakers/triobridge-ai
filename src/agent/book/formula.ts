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
  overlaps,
  parseArea,
  referencesIn,
  sheetPrefix,
  sizeOf,
  withSheets,
  type Area,
  type Shift,
} from '../../workbook/refs';
import { isSameLabel } from '../../workbook/labels';
import { columnNamed } from '../../workbook/query';
import { noColumn, refuse, type Desk } from './changes';
import { sheetNamed, type BookRead } from './read';

/** Signs of other languages and of books, as Excel writes them. */
const SIGNS: Record<string, string> = {
  ...{ '==': '=', '!=': '<>', '≠': '<>', '≥': '>=', '≤': '<=' },
  ...{ '×': '*', '÷': '/', '−': '-' },
};
/** “≥ 100” as “>= 100”. */
export const plainSigns = (text: string): string => text.replace(/[≥≤≠]/g, (one) => SIGNS[one]);
/**
 * A formula with the signs that Excel knows. Models also use full-width ones, “these” quotes, which
 * need no \\ in JSON, and 'those' of other languages, which are for the names of sheets here.
 */
function ascii(formula: string): string {
  const quoted = (text: string) => `"${text.replace(/"/g, '""')}"`;
  return formula.replace(
    /"[^"]*"|[“”„＂]([^“”„＂]*)[“”＂]|(‘[^’]*’|'(?:[^']|'')*')(?=([![])?)|==|!=|[≠≥≤×÷−]|[＝（），；：＋－＊／＜＞％＆！]/g,
    (one: string, text?: string, single?: string, ofSheet?: string) => {
      if (text !== undefined) return quoted(text);
      if (single !== undefined) {
        const name = single.slice(1, -1);
        const own = single.startsWith("'") ? name : name.replace(/'/g, "''");
        return ofSheet ? `'${own}'` : quoted(own.replace(/''/g, "'"));
      }
      return one.startsWith('"')
        ? one
        : (SIGNS[one] ?? String.fromCharCode(one.charCodeAt(0) - 0xfee0));
    },
  );
}

/**
 * A formula for several rows that only takes cells of the row with the names, as it is for a row of
 * values: with the name in its range, a model writes it for that row.
 */
export function belowNames(
  formula: string,
  block: BlockInfo | undefined,
  { sheet, top }: Area,
): string {
  const { header } = block ?? {};
  // With a $ the names themselves are meant.
  if (header === undefined || top <= header || /\$\d/.test(formula)) return formula;
  const cells = referencesIn(formula, sheet).filter((one) => one.sheet === sheet);
  if (!cells.length || cells.some((one) => one.top !== header || one.bottom !== header))
    return formula;
  return mapped(formula, sheet, (one) =>
    one.sheet === sheet ? { ...one, top, bottom: top } : one,
  );
}
/** What a formula says that is nothing but a text or a number, such as ="North". */
export function literalOf(formula: string): string | number | undefined {
  const [, text, number] =
    /^[=＝]\s*(?:"((?:[^"]|"")*)"|(-?\d+(?:\.\d+)?))$/.exec(formula.trim()) ?? [];
  return text !== undefined ? text.replace(/""/g, '"') : number && Number(number);
}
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
/** Whether a text is what a function takes as its argument at a place, counted from 0. */
function takesText(name: string, at: number): boolean {
  if (/^(?:COUNT|SUM|AVERAGE)IF$/.test(name)) return at === 1;
  if (name === 'COUNTIFS' || name === 'IFS') return at % 2 === 1;
  if (/^(?:SUM|AVERAGE|MAX|MIN)IFS$/.test(name)) return at > 0 && at % 2 === 0;
  if (/^(?:X?MATCH|[VHX]?LOOKUP|FIND|SEARCH)$/.test(name)) return at === 0;
  return /^(?:IF|IFERROR|IFNA|SWITCH|SUBSTITUTE)$/.test(name)
    ? at > 0
    : /^(?:EXACT|CONCAT(?:ENATE)?|TEXTJOIN)$/.test(name);
}
/** The function that a part of a formula is an argument of, which one, and of how many. */
function argumentAt(
  formula: string,
  from: number,
  to: number,
): { name: string; at: number; of: number } | undefined {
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
  if (!own) return undefined;
  const at = own.commas.findIndex((comma) => comma >= to);
  const start = at ? own.commas[at - 1] : own.open;
  const alone = formula.slice(start + 1, own.commas[at]).trim() === formula.slice(from, to).trim();
  return alone ? { name: own.name, at, of: own.commas.length } : undefined;
}
/** Whether a part of a formula is all of an argument for which a function takes many cells. */
function isColumn(formula: string, from: number, to: number): boolean {
  const own = argumentAt(formula, from, to);
  return own !== undefined && takesColumn(own.name, own.at, own.of);
}

/** What isn't looked into: texts, names of sheets and what is in brackets. */
const CLOSED = String.raw`"(?:[^"]|"")*"|'(?:[^']|'')+'!|\[(?:[^[\]]|\[[^\]]*\])*\]`;
/** A cell or a column right before a comparison. */
const COMPARED =
  /((?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\[@?[^[\]]+\])\s*(?:[<>]=?|=|<>)\s*$/iu;
/**
 * Dates as Excel takes them: 2026-03-15 would be a sum there, and beside a date "2026-03-15" a
 * text, which is always more than that. 2026/3/15 can also be meant as it is.
 */
function withDates({ read }: Desk, formula: string, { sheet, top }: Area): string {
  const day = '\\d{4}([-/])\\d{1,2}';
  const dates = new RegExp(
    `"(${day}\\2\\d{1,2})"|${CLOSED}|([\\p{L}\\p{N}_.$]?)(${day}\\5\\d{1,2})(?![\\p{L}\\p{N}_.])`,
    'giu',
  );
  const written = (text: string) => {
    const [year, month, day] = text.split(/[-/]/).map(Number);
    const isDate = year >= 1900 && year < 2200 && month >= 1 && month <= 12 && day >= 1 && day < 32;
    return isDate ? `DATE(${year},${month},${day})` : undefined;
  };
  const isDated = (cell: string) => {
    const [, name] = /^\[@?([^[\]]+)\]$/.exec(cell) ?? [];
    const area = name ? undefined : parseArea(cell.replace(/\$/g, ''), sheet);
    const own = area && sheetNamed(read.info, area.sheet)?.name;
    return (read.blocks.get(own ?? sheet) ?? []).some(
      (block) =>
        (area ? overlaps(block.area, { ...area, sheet: own! }) : top >= block.area.top) &&
        block.columns.some(
          ({ column, kind }) =>
            kind === 'date' && column === (area ? area.left : columnNamed(block, name)),
        ),
    );
  };
  return formula.replace(dates, (all, ...parts: (string | number | undefined)[]) => {
    const [quoted, , before, bare, sign, at] = parts as (string | undefined)[];
    if (before) return all;
    const text = quoted ?? bare;
    if (!text || (bare && sign === '-')) return (text && written(text)) || all;
    const [, cell] = COMPARED.exec(formula.slice(0, Number(at))) ?? [];
    return (cell && isDated(cell) && written(text)) || all;
  });
}
/** The names that the workbook gives cells or numbers. */
const namesIn = ({ info }: BookRead): string[] =>
  (info.names ?? []).map(({ name }) => name.replace(/^.*!/, '').toLowerCase());
/**
 * The words of a formula that are nothing in this workbook. One that a cell is held against, or
 * that a function takes a text for, only lacks its quotes. Excel would give #NAME? for any.
 */
function withQuotes({ read }: Desk, formula: string): string {
  if (/\b(?:LET|LAMBDA)\s*\(/i.test(formula)) return formula;
  const { info, blocks, grids } = read;
  const known = new Set([
    ...['true', 'false', ...namesIn(read)],
    ...info.sheets.flatMap(({ tables }) => tables.map(({ name }) => name.toLowerCase())),
  ]);
  const words = new RegExp(
    `${CLOSED}|#[A-Z\\d/]+[!?]?|\\$?[A-Z]{1,3}(?:\\$?\\d+|:\\$?[A-Z]{1,3})(?![\\p{L}\\p{N}_.(])|([\\p{L}_][\\p{L}\\p{N}_.]*(?: +[\\p{L}\\p{N}_.]+)*)`,
    'giu',
  );
  return formula.replace(words, (all, word: string | undefined, at: number) => {
    const [before, after] = [formula.slice(0, at), formula.slice(at + all.length)];
    if (!word || /[\p{L}\p{N}_.!$]$/u.test(before) || /^(?:\s*\(|[![:])/.test(after)) return all;
    if (known.has(word.toLowerCase()) || [...grids.values()].some((grid) => grid.uses(word)))
      return all;
    const ends = /^\s*(?:[,)]|$)/.test(after);
    // Not for the sign that the formula begins with.
    if (ends && /[^\s=<>(,;]\s*(?:=|<>)\s*$/.test(before)) return `"${word}"`;
    const column = (word.length > 2 ? [...blocks.values()] : [])
      .flat()
      .flatMap((block) =>
        block.columns.flatMap(({ name }) =>
          name && isSameLabel(name, word) ? [{ name: name.trim(), block }] : [],
        ),
      )[0];
    if (column)
      return refuse(
        `${word} is no name here. The column “${column.name}” of ${addressOf(column.block.area)} is ${sheetPrefix(column.block.area.sheet)}${column.name}, and "${word}" would be a text`,
      );
    const own = argumentAt(formula, at, at + all.length);
    if (own && takesText(own.name, own.at)) return `"${word}"`;
    return refuse(`${word} is no function, column or name here. A text goes in quotes: "${word}"`);
  });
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
/** The table that names in the formula of a cell are about: one it is beside, or the largest. */
export function tableNear(desk: Desk, formula: string, place: Area): BlockInfo | undefined {
  const names = [...formula.matchAll(NAMED)].flatMap(([, before, , , name]) =>
    name && !before && !name.startsWith('#') ? [name] : [],
  );
  const has = (block: BlockInfo) => names.every((name) => columnNamed(block, name) !== undefined);
  const far = ({ area }: BlockInfo) => Math.max(area.left - place.left, place.left - area.right);
  const beside = (desk.read.blocks.get(place.sheet) ?? [])
    .filter(({ area }) => place.top >= area.top && place.top <= area.bottom)
    .sort((a, b) => far(a) - far(b));
  return beside.find(has) ?? beside[0] ?? mainOf(desk, place.sheet);
}
/**
 * The names of columns that are left in the formula of a cell. Alone in SUM and the like they mean
 * all of it, wherever the cell is, and otherwise the cell in its row.
 */
function withNear(desk: Desk, formula: string, place: Area): string {
  const near = tableNear(desk, formula, place);
  // In a native table Excel knows them itself.
  if (!near || (near.table && contains(near.area, place))) return formula;
  const inRow = place.top >= near.body.top && place.top <= near.body.bottom;
  const taken = namesIn(desk.read);
  return withCells(formula, near, place.top, { onlyWhole: !inRow, ofOthers: true, taken });
}
const TOTAL = /^(?:(?:grand|sub)\s*)?totals?$|^(?:合计|总计|小计|总和|总额)$/i;
/** Refuses names in brackets that are nowhere: Excel would take none of them. */
function checkNames(desk: Desk, formula: string, place: Area) {
  if (/\[\s*#|\[\[/.test(formula)) return;
  const near = tableNear(desk, formula, place);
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
    } else if (columnNamed(near, name) === undefined) noColumn(desk, near, name);
    // In a native table [@Amount] is a cell of its row.
    else if (!near.table || !contains(near.area, place))
      refuse(
        `${text} is the cell of a row, and ${addressOf(place, false)} is beside none of ${addressOf(near.area)}. Alone in SUM, COUNTIFS or the like it is the whole column. For one cell give its address`,
      );
  }
}
/** A formula with the cells for the names of columns, of the table it is about and of others. */
export const withNames = (
  desk: Desk,
  formula: string,
  block: BlockInfo,
  row: number,
  { fixed = false } = {},
): string =>
  withCells(withOthers(desk, formula, block, fixed), block, row, {
    ...{ fixed, taken: namesIn(desk.read) },
  });

/**
 * A formula in which columns stand by their names, [Revenue] or just Revenue, with the cells of a
 * row of the block instead, or with the whole column where a function takes many cells. In a rule
 * for several columns the names mean the same column everywhere.
 */
export function withCells(
  formula: string,
  { columns, body }: Pick<BlockInfo, 'body'> & { columns: Pick<Column, 'name' | 'column'>[] },
  row: number,
  {
    fixed = false,
    /** Only for what stands for a whole column: it is in no row of the table. */
    onlyWhole = false,
    /** Sales[Revenue] is another table's, and stays. */
    ofOthers = false,
    /** Names of the workbook, which come before those of columns where there are no brackets. */
    taken = [] as string[],
  } = {},
): string {
  const names = columns
    .filter(({ name }) => name)
    .map(({ name, column }) => ({ name: name.trim().toLowerCase(), letter: columnName(column) }))
    .sort((a, b) => b.name.length - a.name.length);
  const letters = columns.map(({ column }) => columnName(column));
  const cellOf = (name: string, from: number, to: number, text: string) => {
    const plain = name.trim();
    const [, ranged] = /^\$?([A-Z]{1,3})\$?\d+:\$?\1\$?\d+$/i.exec(plain) ?? [];
    // [C] and [C2:C9] are the column C, and [C2] is the cell.
    const isCell = /^\$?[A-Z]{1,3}\$?\d+$/i.test(plain);
    const like = isCell ? undefined : columnNamed({ columns }, plain);
    const letter =
      names.find((one) => one.name === plain.toLowerCase())?.letter ??
      letters.find((one) => one === (ranged ?? plain).toUpperCase()) ??
      (like && columnName(like));
    if (!letter)
      return isCell ? plain.toUpperCase().replace(/^(?!\$)/, fixed ? '$' : '') : undefined;
    if (isColumn(text, from, to)) return `$${letter}$${body.top}:$${letter}$${body.bottom}`;
    return onlyWhole ? undefined : `${fixed ? '$' : ''}${letter}${row}`;
  };
  const bracketed = formula.replace(
    /"[^"]*"|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)?\[(@?)\[?([^[\]]+)\]?\]/gu,
    (all, before: string | undefined, sign: string, name: string | undefined, from: number) => {
      // “[h]:mm” is the format of a time.
      if (!name || (before && ofOthers)) return all;
      // With the sign it is always the cell of the row.
      return (
        (sign || name.startsWith('@')
          ? cellOf(name.replace(/^@/, ''), 0, 0, '')
          : cellOf(name, from, from + all.length, formula)) ?? all
      );
    },
  );
  // Without brackets only what can’t be a number or a cell.
  const bare = names.filter(
    ({ name }) => /\p{L}/u.test(name) && !parseArea(name, '') && !taken.includes(name),
  );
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
export function formulaFor(
  desk: Desk,
  given: string,
  place: Area,
  {
    ofRule = false,
    /** It is about what is in its own cell now, and won't stand there. */
    inPlace = false,
  } = {},
): string {
  const { read } = desk;
  const named = withOthers(desk, given, undefined, ofRule);
  const celled = ofRule ? named : withNear(desk, named, place);
  const text = withQuotes(desk, withDates(desk, celled, place));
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
    if (inPlace && sizeOf(area) === 1) continue;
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
