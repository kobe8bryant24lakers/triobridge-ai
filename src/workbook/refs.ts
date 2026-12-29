// Addresses of cells, and the references in formulas.

/** Cells of a sheet, by rows and columns from 1, the last ones included. */
export interface Area {
  sheet: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export const MOST_ROWS = 1_048_576;
export const MOST_COLUMNS = 16_384;

export function columnName(number: number): string {
  let name = '';
  for (let left = number; left > 0; left = Math.floor((left - 1) / 26))
    name = String.fromCharCode(65 + ((left - 1) % 26)) + name;
  return name;
}
export const columnNumber = (name: string): number =>
  [...name.toUpperCase()].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0);

/** A cell, a range, whole columns or whole rows, without a sheet. */
const CELLS =
  /^(?:(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Z]{1,3})(\$?)(\d{1,7}))?|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})|(\$?)(\d{1,7}):(\$?)(\d{1,7}))$/i;

/** One end of a reference: a row and a column, and whether each stays when it is moved. */
interface End {
  row?: number;
  column?: number;
  rowStays?: boolean;
  columnStays?: boolean;
}
function endsOf(text: string): [End, End] | undefined {
  const found = CELLS.exec(text);
  if (!found) return undefined;
  const [, c1, a, r1, b, c2, c, r2, d, w1, e, w2, f, h1, g, h2, h] = found;
  const end = (column?: string, columnStays?: string, row?: string, rowStays?: string): End => ({
    ...(column && { column: columnNumber(column), columnStays: columnStays === '$' }),
    ...(row && { row: Number(row), rowStays: rowStays === '$' }),
  });
  const ends: [End, End] = a
    ? [end(a, c1, b, r1), c ? end(c, c2, d, r2) : end(a, c1, b, r1)]
    : e
      ? [end(e, w1), end(f, w2)]
      : [end(undefined, undefined, g, h1), end(undefined, undefined, h, h2)];
  const fits = ends.every(
    ({ row = 1, column = 1 }) =>
      row >= 1 && row <= MOST_ROWS && column >= 1 && column <= MOST_COLUMNS,
  );
  return fits ? ends : undefined;
}
function areaOf(sheet: string, [one, other]: [End, End]): Area {
  const [rows, columns] = [
    [one.row ?? 1, other.row ?? MOST_ROWS],
    [one.column ?? 1, other.column ?? MOST_COLUMNS],
  ];
  return {
    sheet,
    top: Math.min(...rows),
    left: Math.min(...columns),
    bottom: Math.max(...rows),
    right: Math.max(...columns),
  };
}

const unquoted = (name: string) =>
  name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name;

/** Reads an address as Excel or a model writes it. Without a sheet it is on `sheet`. */
export function parseArea(text: string, sheet: string): Area | undefined {
  const words = text.trim();
  const at = words.lastIndexOf('!');
  const ends = endsOf(words.slice(at + 1).trim());
  if (!ends || at === 0) return undefined;
  return areaOf(at < 0 ? sheet : unquoted(words.slice(0, at).trim()), ends);
}

/** A sheet's name as it stands before the !, in quotes where it needs them. */
export function sheetPrefix(name: string): string {
  const plain =
    /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) &&
    !/^[A-Z]{1,3}\d+$/i.test(name) &&
    !/^(?:R\d*(?:C\d*)?|C\d*|TRUE|FALSE)$/i.test(name);
  return `${plain ? name : `'${name.replace(/'/g, "''")}'`}!`;
}
export function addressOf({ sheet, top, left, bottom, right }: Area, withSheet = true): string {
  const [first, last] = [columnName(left), columnName(right)];
  const cells =
    top === 1 && bottom === MOST_ROWS
      ? `${first}:${last}`
      : left === 1 && right === MOST_COLUMNS
        ? `${top}:${bottom}`
        : top === bottom && left === right
          ? `${first}${top}`
          : `${first}${top}:${last}${bottom}`;
  return (withSheet ? sheetPrefix(sheet) : '') + cells;
}

export const overlaps = (one: Area, other: Area): boolean =>
  one.sheet === other.sheet &&
  one.top <= other.bottom &&
  other.top <= one.bottom &&
  one.left <= other.right &&
  other.left <= one.right;
export const contains = (outer: Area, inner: Area): boolean =>
  outer.sheet === inner.sheet &&
  outer.top <= inner.top &&
  outer.left <= inner.left &&
  outer.bottom >= inner.bottom &&
  outer.right >= inner.right;
export const cellAt = (sheet: string, row: number, column: number): Area => ({
  ...{ sheet, top: row, left: column, bottom: row, right: column },
});
export const rowsOf = ({ top, bottom }: Area) => bottom - top + 1;
export const columnsOf = ({ left, right }: Area) => right - left + 1;
export const sizeOf = (area: Area) => rowsOf(area) * columnsOf(area);
/** Whether an area is of whole columns, not of rows. */
export const isColumns = ({ top, bottom }: Area) => top === 1 && bottom >= MOST_ROWS;

/** A piece of a formula: a reference to cells, or anything between two of them. */
interface Piece {
  text: string;
  /** The sheet as it is written, with its !. */
  prefix?: string;
  ends?: [End, End];
}
const NAME = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u;
const PREFIX = /^(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/u;
const REFERENCE =
  /^(?:\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\p{L}\p{N}_.(])/iu;

/** What no reference, name or number begins with. */
const SIGNS = new Set('=+-*/^&<>%(),;: ');

/** Cuts a formula at its references. Texts, names, functions and columns of tables aren't any. */
function piecesOf(formula: string): Piece[] {
  const pieces: Piece[] = [];
  let other = '';
  const take = (text: string) => (other += text);
  for (let at = 0; at < formula.length;) {
    if (SIGNS.has(formula[at])) {
      take(formula[at++]);
      continue;
    }
    const rest = formula.slice(at);
    if (rest[0] === '"') {
      const text = /^"(?:[^"]|"")*"?/.exec(rest)![0];
      take(text);
      at += text.length;
      continue;
    }
    if (rest[0] === '[') {
      // A column of a table, or another workbook.
      let depth = 0;
      let end = 0;
      do {
        if (rest[end] === "'") end++;
        else if (rest[end] === '[') depth++;
        else if (rest[end] === ']') depth--;
        end++;
      } while (depth > 0 && end < rest.length);
      take(rest.slice(0, end));
      at += end;
      continue;
    }
    const prefix = PREFIX.exec(rest)?.[0] ?? '';
    const reference = REFERENCE.exec(rest.slice(prefix.length))?.[0];
    const ends = reference && endsOf(reference);
    if (reference && ends) {
      if (other) pieces.push({ text: other });
      other = '';
      pieces.push({ text: prefix + reference, prefix, ends });
      at += prefix.length + reference.length;
      continue;
    }
    // A name or a number goes whole, or its end could look like a cell.
    const word =
      prefix || NAME.exec(rest)?.[0] || /^\d+(?:\.\d+)?(?:E[+-]?\d+)?/i.exec(rest)?.[0] || rest[0];
    take(word);
    at += word.length;
  }
  if (other) pieces.push({ text: other });
  return pieces;
}

/** The cells a formula on `sheet` refers to, in order. */
export const referencesIn = (formula: string, sheet: string): Area[] =>
  piecesOf(formula).flatMap(({ ends, prefix }) =>
    ends ? [areaOf(prefix ? unquoted(prefix.slice(0, -1)) : sheet, ends)] : [],
  );

/** One end of a reference as it is written, some rows and columns further, or nothing. */
function moved(end: End, rows: number, columns: number): string | undefined {
  const column = end.column && end.column + (end.columnStays ? 0 : columns);
  const row = end.row && end.row + (end.rowStays ? 0 : rows);
  if (column !== undefined && (column < 1 || column > MOST_COLUMNS)) return undefined;
  if (row !== undefined && (row < 1 || row > MOST_ROWS)) return undefined;
  return [
    column === undefined ? '' : `${end.columnStays ? '$' : ''}${columnName(column)}`,
    row === undefined ? '' : `${end.rowStays ? '$' : ''}${row}`,
  ].join('');
}
/** A formula with other names for its sheets. What is on a sheet without a name is gone. */
export const withSheets = (formula: string, nameOf: (name: string) => string | undefined): string =>
  piecesOf(formula)
    .map(({ text, prefix, ends }) => {
      if (!ends || !prefix) return text;
      const own = unquoted(prefix.slice(0, -1));
      const name = nameOf(own);
      if (name === undefined) return '#REF!';
      return name === own ? text : `${sheetPrefix(name)}${text.slice(prefix.length)}`;
    })
    .join('');

/** A formula as Excel fills it into the cell so many rows below and columns to the right. */
export const shifted = (formula: string, rows: number, columns: number): string =>
  piecesOf(formula)
    .map(({ text, prefix, ends }) => {
      if (!ends) return text;
      const [one, other] = ends.map((end) => moved(end, rows, columns));
      if (one === undefined || other === undefined) return `${prefix}#REF!`;
      return `${prefix}${text.includes(':') ? `${one}:${other}` : one}`;
    })
    .join('');

/** A formula in which the ranges over several rows that `keeps` names stay when it is filled down. */
export const anchored = (formula: string, sheet: string, keeps: (area: Area) => boolean): string =>
  piecesOf(formula)
    .map(({ text, prefix, ends }) => {
      if (!ends) return text;
      const moves = ends.every(({ row, rowStays }) => row !== undefined && !rowStays);
      const own = areaOf(prefix ? unquoted(prefix.slice(0, -1)) : sheet, ends);
      if (!moves || own.top === own.bottom || !keeps(own)) return text;
      return `${prefix}${ends.map((end) => moved({ ...end, rowStays: true }, 0, 0)).join(':')}`;
    })
    .join('');

/**
 * The formula of a rule for whole rows, with $ before its columns: =E2="Paid" colors a row by E. A
 * model often forgets the sign. Where the formula is about the first cell of the area itself, each
 * cell is held against its own neighbors, and it stays.
 */
export function rowWise(formula: string, area: Area): string {
  const pieces = piecesOf(formula);
  const single = ({ text, prefix = '', ends }: Piece) =>
    ends &&
    !text.slice(prefix.length).includes(':') &&
    (!prefix || unquoted(prefix.slice(0, -1)) === area.sheet)
      ? ends[0]
      : undefined;
  const isOwn = pieces.some((piece) => {
    const end = single(piece);
    return end?.row === area.top && end.column === area.left && !end.columnStays;
  });
  if (area.left === area.right || isOwn) return formula;
  return pieces
    .map((piece) => {
      const end = single(piece);
      return end?.row === area.top && end.column !== undefined
        ? `${piece.prefix ?? ''}${moved({ ...end, columnStays: true }, 0, 0)}`
        : piece.text;
    })
    .join('');
}

/** Cells that came or went: whole rows or columns, or a part of them. */
export interface Shift {
  area: Area;
  added: boolean;
  /** What follows moves up and down, or to the sides. */
  along: 'rows' | 'columns';
}
/** Where cells are once others have come or gone, or nothing when they are gone themselves. */
export function areaAfter(own: Area, { area, added, along }: Shift): Area | undefined {
  const down = along === 'rows';
  if (own.sheet.toLowerCase() !== area.sheet.toLowerCase()) return own;
  const beside = down
    ? own.left < area.left || own.right > area.right
    : own.top < area.top || own.bottom > area.bottom;
  const [first, last] = down ? [own.top, own.bottom] : [own.left, own.right];
  // Whole columns and rows stay what they are.
  if (beside || (first === 1 && last === (down ? MOST_ROWS : MOST_COLUMNS))) return own;
  const [from, to] = down ? [area.top, area.bottom] : [area.left, area.right];
  const count = to - from + 1;
  const [start, end] = added
    ? [first >= from ? first + count : first, last >= from ? last + count : last]
    : [
        first > to ? first - count : Math.min(first, from),
        last > to ? last - count : Math.min(last, from - 1),
      ];
  if (end < start) return undefined;
  return down ? { ...own, top: start, bottom: end } : { ...own, left: start, right: end };
}
/** Where cells are once others have come and gone, one change after the other. */
export const areaNow = (area: Area, shifts: Shift[]): Area | undefined => {
  let now: Area | undefined = area;
  for (const shift of shifts) if (now) now = areaAfter(now, shift);
  return now;
};
/** A formula whose references go where `next` says, and are lost where it says nothing. */
export const mapped = (
  formula: string,
  sheet: string,
  next: (area: Area) => Area | undefined,
): string =>
  piecesOf(formula)
    .map(({ text, prefix, ends }) => {
      if (!ends) return text;
      const own = areaOf(prefix ? unquoted(prefix.slice(0, -1)) : sheet, ends);
      const now = next(own);
      if (now === own) return text;
      if (!now) return `${prefix}#REF!`;
      const [one, other] = ends.map((end) =>
        moved(
          {
            ...end,
            ...(end.row && { row: end.row === own.top ? now.top : now.bottom }),
            ...(end.column && { column: end.column === own.left ? now.left : now.right }),
          },
          0,
          0,
        ),
      );
      return `${prefix}${text.includes(':') ? `${one}:${other}` : one}`;
    })
    .join('');
/**
 * A formula on `sheet` once cells have come or gone. What it refers to is followed, and lost when
 * it was deleted.
 */
export const adjusted = (formula: string, sheet: string, ...shifts: Shift[]): string =>
  shifts.length ? mapped(formula, sheet, (area) => areaNow(area, shifts)) : formula;

/** A formula whose ranges that end with the cells of `area` go on to row `bottom`. */
export const stretched = (formula: string, sheet: string, area: Area, bottom: number): string =>
  mapped(formula, sheet, (own) => {
    const goesOn =
      own.sheet.toLowerCase() === area.sheet.toLowerCase() &&
      own.bottom === area.bottom &&
      own.top < own.bottom &&
      own.top >= area.top - 1 &&
      own.left >= area.left &&
      own.right <= area.right;
    return goesOn ? { ...own, bottom } : own;
  });

/**
 * A formula in terms of where it stands. Two cells of a column that do the same with their own
 * rows have the same one.
 */
export const relativeTo = (formula: string, row: number, column: number): string =>
  piecesOf(formula)
    .map(({ text, prefix, ends }) => {
      if (!ends) return text.startsWith('"') ? text : text.toUpperCase();
      const part = (own: number | undefined, stays: boolean | undefined, from: number) =>
        own === undefined ? '' : stays ? String(own) : `[${own - from}]`;
      return `${prefix}${ends
        .map(
          (end) =>
            `R${part(end.row, end.rowStays, row)}C${part(end.column, end.columnStays, column)}`,
        )
        .join(':')}`;
    })
    .join('');

/**
 * A formula with its cells named by how far they are from the one it stands in, as Excel writes it
 * in R1C1 style. It means the same wherever the cursor is.
 */
export const inR1C1 = (formula: string, row: number, column: number): string =>
  piecesOf(formula)
    .map(({ text, prefix, ends }) => {
      if (!ends) return text;
      const part = (
        letter: string,
        own: number | undefined,
        stays: boolean | undefined,
        from: number,
      ) =>
        own === undefined ? '' : `${letter}${stays ? own : own === from ? '' : `[${own - from}]`}`;
      const [one, other] = ends.map(
        (end) =>
          part('R', end.row, end.rowStays, row) + part('C', end.column, end.columnStays, column),
      );
      return `${prefix}${text.includes(':') ? `${one}:${other}` : one}`;
    })
    .join('');
