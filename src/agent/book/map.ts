import type { Grid } from '../../workbook/grid';
import { isDateFormat, isoOf } from '../../workbook/numbers';
import type { BlockInfo, Column } from '../../workbook/profile';
import {
  addressOf,
  cellAt,
  columnName,
  overlaps,
  parseArea,
  referencesIn,
  relativeTo,
  sheetPrefix,
  rowsOf,
  sizeOf,
  type Area,
} from '../../workbook/refs';
import { isError, type BookInfo, type Cell, type SheetInfo } from '../../workbook/types';
import { selectedAreas, sheetNamed, type BookRead } from './read';

/** How much of a request the workbook may take, in characters. */
export const BOOK_ROOM = 60_000;
/** As much of a text in a cell as is shown in a table. */
const MOST_TEXT = 200;
/** Tables of so many rows are shown whole, where there is room. */
const WHOLE = 300;
const FIRST = 5;
const LAST = 2;

/** A value as the model reads and writes it: dates as 2026-03-05, texts in quotes when they need them. */
export function shownValue(value: Cell, format: string, most = MOST_TEXT): string {
  if (value === null) return '';
  if (typeof value === 'number')
    return isDateFormat(format) ? isoOf(value) : String(Number(value.toPrecision(12)));
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (isError(value)) return value;
  const text = value.length > most ? `${value.slice(0, most)}…` : value;
  // What could be taken for a number or for the end of a cell is quoted.
  return /^\s|\s$|\s{2,}|[|\n"]|^[\d.,¥$€%/-]+$|^$/.test(text) ? JSON.stringify(text) : text;
}
function cell(grid: Grid, row: number, column: number, filled?: Column, most?: number): string {
  const value = shownValue(grid.value(row, column), grid.format(row, column), most);
  const formula = grid.formula(row, column);
  if (!formula) return value;
  // A formula that is filled down is shown once.
  const again =
    filled?.formula &&
    filled.formula.row !== row &&
    relativeTo(formula, row, column) ===
      relativeTo(filled.formula.text, filled.formula.row, column);
  return again ? value : `${value} {${formula}}`.trim();
}
function rowLine(
  grid: Grid,
  row: number,
  { left, right }: Area,
  columns: Column[] = [],
  most?: number,
): string {
  const cells: string[] = [];
  for (let column = left; column <= right; column++)
    cells.push(
      cell(
        grid,
        row,
        column,
        columns.find((one) => one.column === column),
        most,
      ),
    );
  return `${row} | ${cells.join(' | ')}`.trimEnd();
}

const few = <T>(all: T[], most: number, say: (one: T) => string, noun = 'more') =>
  all.slice(0, most).map(say).join(', ') +
  (all.length > most ? ` and ${all.length - most} ${noun}` : '');
const number = (value: number) => String(Number(value.toPrecision(10)));

/** What all rows of a column say of it. `brief` leaves out what its cells show anyway. */
function columnLine(grid: Grid, column: Column, brief: boolean): string | undefined {
  const letter = columnName(column.column);
  const at = (row: number) => `${letter}${row}`;
  const value = (row: number) => JSON.stringify(grid.value(row, column.column));
  const { kind, formula, filled, min, max, sum, distinct, values, formats } = column;
  const facts: string[] = [];
  const range =
    min !== undefined && max !== undefined
      ? kind === 'date'
        ? ` ${isoOf(min)} to ${isoOf(max)}`
        : ` ${number(min)} to ${number(max)}`
      : '';
  if (formula && formula.count > 1 && !brief)
    facts.push(`${formula.text} filled down${range && `,${range}`}`);
  else if (kind === 'text' && !brief)
    facts.push(
      `text, ${distinct} different${
        distinct <= 12 && distinct < filled
          ? `: ${values.map(([one, times]) => `${shownValue(one, 'General')} ${times}`).join(', ')}`
          : ''
      }`,
    );
  else if (kind !== 'empty' || !brief)
    facts.push(
      `${kind === 'number' ? 'numbers' : kind === 'date' ? 'dates' : kind}${brief ? '' : range}`,
    );
  if (sum !== undefined && !brief) facts.push(`sum ${number(sum)}`);
  const [main, ...others] = formats;
  if (main && main[0] !== 'General' && !brief) facts.push(main[0]);
  const wrong: string[] = [];
  const add = (words: string, rows: number[], say: (row: number) => string) =>
    rows.length && wrong.push(`${words}: ${few(rows, 5, say)}`);
  if (others.length && kind !== 'mixed')
    wrong.push(`SEVERAL FORMATS: ${few(formats, 5, ([code, times]) => `${code} ${times}`)}`);
  add('TEXT, NO NUMBER', column.numbersAsText, (row) => `${at(row)} ${value(row)}`);
  add('TEXT, NO DATE', column.datesAsText, (row) => `${at(row)} ${value(row)}`);
  if (column.variants.length)
    wrong.push(
      `SPELLINGS: ${few(column.variants, 6, ({ to, from }) => `${from.map((one) => JSON.stringify(one)).join(', ')} for ${JSON.stringify(to)}`)}`,
    );
  add('STRAY SPACES', column.spaces, at);
  add('A VALUE AMONG FORMULAS', column.constants, (row) => `${at(row)} ${value(row)}`);
  add('ANOTHER FORMULA', column.odd, (row) => `${at(row)} ${grid.formula(row, column.column)}`);
  add('ERRORS', column.errors, (row) => `${at(row)} ${String(grid.value(row, column.column))}`);
  if (column.blanks.length && filled)
    (brief ? wrong : facts).push(`empty: ${few(column.blanks, 5, at)}`);
  if (brief && !wrong.length) return undefined;
  return `${letter} ${column.name || '(no name)'}: ${[facts.join(', '), ...wrong].filter(Boolean).join('; ')}`;
}

/** Whether nothing in a block looks wrong. A model that isn’t told finds something all the same. */
const isTidy = ({ body, columns, duplicates, emptyRows }: BlockInfo) =>
  rowsOf(body) > 3 &&
  !duplicates.length &&
  !emptyRows.length &&
  columns.every(
    ({ kind, formats, ...own }) =>
      (kind === 'mixed' || formats.length < 2) &&
      [
        ...[own.numbersAsText, own.datesAsText, own.variants, own.spaces],
        ...[own.constants, own.odd, own.errors],
      ].every((rows) => !rows.length),
  );
/** A block with all its rows, or with the first and last ones. */
function blockListing(grid: Grid, block: BlockInfo, whole: boolean, asked: Area[] = []): string {
  const { area, body, header, total, columns, title, table } = block;
  const single = sizeOf(area) === 1;
  if (single) return rowLine(grid, area.top, area);
  const about = [
    `${table ? `Table “${table}”` : 'Table'} ${addressOf(area, false)}`,
    title && `title “${title}”`,
    header ? `header in row ${header}` : 'no header',
    `rows ${body.top} to ${body.bottom}`,
    total &&
      (total < area.bottom ? `totals in rows ${total} to ${area.bottom}` : `total in row ${total}`),
  ];
  const rows: number[] = [];
  for (let row = area.top; row <= area.bottom; row++) rows.push(row);
  const isShown = (row: number) =>
    whole ||
    row < body.top + FIRST ||
    row > body.bottom - LAST ||
    asked.some(({ top, bottom }) => row >= top && row <= bottom);
  const lines: string[] = [];
  let hidden: number[] = [];
  const close = () => {
    if (hidden.length)
      lines.push(`… rows ${hidden[0]} to ${hidden[hidden.length - 1]} aren’t shown`);
    hidden = [];
  };
  for (const row of rows) {
    if (!isShown(row)) {
      hidden.push(row);
      continue;
    }
    close();
    lines.push(rowLine(grid, row, area, columns));
  }
  close();
  const { duplicates, emptyRows } = block;
  // Nobody has to add up what is shown.
  const sums =
    whole && !total && body.bottom - body.top > 1
      ? columns.filter(({ kind, sum }) => kind === 'number' && sum !== undefined)
      : [];
  return [
    about.filter(Boolean).join(', '),
    ...columns.flatMap((column) => columnLine(grid, column, whole) ?? []),
    ...(sums.length
      ? [
          `Sums: ${sums.map(({ name, column, sum }) => `${name || columnName(column)} ${number(sum!)}`).join(', ')}`,
        ]
      : []),
    ...(duplicates.length ? [`REPEATED ROWS: ${few(duplicates, 20, String)}`] : []),
    ...(emptyRows.length ? [`EMPTY ROWS: ${few(emptyRows, 20, String)}`] : []),
    ...(isTidy(block)
      ? [
          'Checked in all rows: no stray spaces, other spellings, texts for numbers or dates, errors, repeated or empty rows',
        ]
      : []),
    // Which letter a column has is nothing to count out.
    ['Row', ...columns.map(({ column }) => columnName(column))].join(' | '),
    ...lines,
  ].join('\n');
}

function sheetLine(sheet: SheetInfo, read: BookRead): string {
  const { charts, frozen, filter, hidden, locked, pivots } = sheet;
  const all = read.partly.get(sheet.name);
  const shown = read.grids.get(sheet.name)?.area.bottom;
  return [
    `Sheet ${sheetPrefix(sheet.name).slice(0, -1)}`,
    !sheet.used && 'empty',
    hidden && 'hidden',
    locked && 'protected: its cells can’t be changed',
    read.unread.includes(sheet.name) && `not read yet, filled ${sheet.used}`,
    all && `only rows 1 to ${shown} of ${all} were read`,
    charts.length &&
      `charts: ${charts.map(({ title, type, name }) => `“${title || name}”${type ? ` (${type})` : ''}`).join(', ')}`,
    pivots?.length && `pivot tables, which can’t be changed: ${pivots.join(', ')}`,
    frozen &&
      `frozen: ${[frozen.rows && `${frozen.rows} rows`, frozen.columns && `${frozen.columns} columns`].filter(Boolean).join(', ')}`,
    filter && `filter on ${filter.range}${filter.hides ? ', which hides rows' : ''}`,
  ]
    .filter(Boolean)
    .join(' · ');
}

/** The workbook as text, within `most` characters: what is selected or `asked` for comes first. */
export function bookListing(
  read: BookRead,
  { most = BOOK_ROOM, asked = [] as Area[] } = {},
): string {
  const { info } = read;
  const about = [
    `${info.sheets.length} sheet${info.sheets.length > 1 ? 's' : ''}. The active one is ${info.active}.`,
    info.manual
      ? ' Formulas are only worked out when the person asks for it (manual calculation).'
      : '',
    info.names?.length
      ? ` Names: ${few(info.names, 20, ({ name, refers }) => `${name} = ${refers}`)}.`
      : '',
  ].join('');
  const near = [...selectedAreas(read), ...asked];
  const parts = info.sheets.flatMap((sheet) =>
    (read.blocks.get(sheet.name) ?? []).map((block) => {
      const grid = read.grids.get(sheet.name)!;
      const size = block.area.bottom - block.area.top + 1;
      const own = asked.filter((area) => overlaps(area, block.area));
      return {
        sheet: sheet.name,
        size,
        long: size <= WHOLE ? blockListing(grid, block, true) : undefined,
        short: blockListing(grid, block, size <= FIRST + LAST + 3, own),
        // Where even that doesn't fit, only what it is.
        least: `Table ${addressOf(block.area, false)}${
          block.columns.some(({ name }) => name)
            ? `: ${block.columns
                .map(({ name }) => name || '?')
                .join(', ')
                .slice(0, 300)}`
            : ''
        }`,
        rank: near.some((area) => overlaps(area, block.area))
          ? 0
          : sheet.name === info.active
            ? 1
            : 2,
      };
    }),
  );
  const lines = new Map(info.sheets.map((sheet) => [sheet.name, sheetLine(sheet, read)]));
  let room =
    most -
    about.length -
    [...lines.values()].reduce((sum, line) => sum + line.length + 2, 0) -
    parts.reduce((sum, { least }) => sum + least.length + 1, 0);
  const texts = new Map(parts.map((part) => [part, part.least]));
  const inOrder = [...parts].sort((a, b) => a.rank - b.rank);
  for (const kind of ['short', 'long'] as const)
    for (const part of inOrder) {
      const text = part[kind];
      const more = text === undefined ? 0 : text.length - texts.get(part)!.length;
      if (text === undefined || more > room) continue;
      room -= more;
      texts.set(part, text);
    }
  return [
    about,
    ...info.sheets.map((sheet) =>
      [
        lines.get(sheet.name),
        ...parts.filter((part) => part.sheet === sheet.name).map((part) => texts.get(part)),
      ].join('\n'),
    ),
  ].join('\n\n');
}

/** Rows and columns that are shown at once, when the model asks for a range. */
const MOST_ROWS_ASKED = 200;
/** Some cells, in full. */
export function rangeListing(read: BookRead, area: Area): string {
  const grid = read.grids.get(area.sheet);
  const name = addressOf(area);
  if (!grid) return `${name}: there is no such sheet`;
  const { top, left, bottom, right } = grid.area;
  const own = {
    sheet: area.sheet,
    top: Math.max(top, area.top),
    left: Math.max(left, area.left),
    bottom: Math.min(bottom, area.bottom),
    right: Math.min(right, area.right),
  };
  if (own.top > own.bottom || own.left > own.right) return `${name} is empty`;
  const last = Math.min(own.bottom, own.top + MOST_ROWS_ASKED - 1);
  const lines: string[] = [];
  for (let row = own.top; row <= last; row++) lines.push(rowLine(grid, row, own, [], 2000));
  return [
    addressOf(own),
    ...lines,
    ...(last < own.bottom ? [`… up to row ${own.bottom}: ask for them in parts, or for sums`] : []),
  ].join('\n');
}

const plainly = (value: Cell) =>
  String(value ?? '')
    .normalize('NFKC')
    .trim()
    .toLowerCase();
/** Why a lookup may not find something that is there: another type, or stray spaces. */
function lookAlikes(read: BookRead, value: Cell, areas: Area[]): string | undefined {
  if (value === null || isError(value)) return undefined;
  for (const area of areas) {
    const grid = read.grids.get(area.sheet);
    if (!grid || area.top === area.bottom) continue;
    for (
      let row = Math.max(area.top, grid.area.top);
      row <= Math.min(area.bottom, grid.area.bottom);
      row++
    ) {
      const other = grid.value(row, area.left);
      if (other === null || plainly(other) !== plainly(value)) continue;
      if (
        typeof other === typeof value &&
        String(other).toLowerCase() === String(value).toLowerCase()
      )
        return undefined;
      const place = addressOf(cellAt(area.sheet, row, area.left));
      return typeof other === typeof value
        ? `${place} has ${JSON.stringify(other)}, which differs in spaces or width`
        : `${place} has ${String(other)} as a ${typeof other === 'number' ? 'number' : 'text'}`;
    }
  }
  return undefined;
}
/** A cell with its formula and what that refers to. */
export function cellListing(read: BookRead, area: Area): string {
  const { sheet, top: row, left: column } = area;
  const grid = read.grids.get(sheet);
  if (!grid) return '';
  const place = addressOf(area);
  const value = shownValue(grid.value(row, column), grid.format(row, column), 2000);
  const formula = grid.formula(row, column);
  if (!formula) return `${place} is ${value === '' ? 'empty' : value}`;
  const refers = referencesIn(formula, sheet).map((one) => ({
    ...one,
    sheet: sheetNamed(read.info, one.sheet)?.name ?? one.sheet,
  }));
  const singles = refers.filter((one) => sizeOf(one) === 1);
  const told = refers.slice(0, 8).map((one) => {
    const own = read.grids.get(one.sheet);
    const name = addressOf(one, one.sheet !== sheet);
    if (!own) return `${name}: there is no sheet of that name`;
    if (sizeOf(one) > 1) return `${name} is a range`;
    const content = own.value(one.top, one.left);
    const words = shownValue(content, own.format(one.top, one.left));
    const kind = typeof content === 'string' && !isError(content) ? ' (a text)' : '';
    const inner = own.formula(one.top, one.left);
    return `${name} is ${words === '' ? 'empty' : words}${kind}${inner ? ` {${inner}}` : ''}`;
  });
  const ranges = refers.filter((one) => sizeOf(one) > 1);
  const alike = singles
    .map((one) =>
      lookAlikes(read, read.grids.get(one.sheet)?.value(one.top, one.left) ?? null, ranges),
    )
    .find(Boolean);
  return [
    `${place} ${formula} gives ${value || 'nothing'}`,
    ...told,
    ...(alike ? [alike] : []),
  ].join('; ');
}

const NAMED =
  /(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?(?![\p{L}\p{N}])/gu;
/** Cells that a text names, and where in it. */
export interface NamedCells {
  at: number;
  text: string;
  area: Area;
}
/** The cells that words name: B145, Prices!A2:B9. Q1 and H2 are quarters and halves of a year. */
export function namedCells(words: string, info: BookInfo): NamedCells[] {
  return [...words.matchAll(NAMED)].flatMap((found) => {
    const [text, sheet, letters, digits, last] = found;
    if (/[\p{L}\p{N}]/u.test(words[found.index - 1] ?? '')) return [];
    if (!sheet && !last && /^[QH]$/.test(letters) && Number(digits) <= 4) return [];
    const area = parseArea(text, info.active);
    const own = area && sheetNamed(info, area.sheet);
    return own ? [{ at: found.index, text, area: { ...area, sheet: own.name } }] : [];
  });
}
export const areasNamed = (words: string, { info }: Pick<BookRead, 'info'>): Area[] =>
  namedCells(words, info).map(({ area }) => area);
/** What is in the cells that a request names, with what they refer to. */
export const cellsNamed = (words: string, read: BookRead): string =>
  areasNamed(words, read)
    .slice(0, 6)
    .map((area) => (sizeOf(area) === 1 ? cellListing(read, area) : rangeListing(read, area)))
    .join('\n');
