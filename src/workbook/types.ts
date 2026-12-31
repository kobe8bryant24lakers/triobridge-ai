/** What a cell holds: null when it is empty, and an error as its text, such as #DIV/0!. */
export type Cell = string | number | boolean | null;

const ERRORS = [
  ...(['#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!'] as const),
  ...(['#SPILL!', '#CALC!', '#FIELD!', '#GETTING_DATA'] as const),
];
export type CellError = (typeof ERRORS)[number];
export const isError = (value: unknown): value is CellError =>
  (ERRORS as unknown[]).includes(value);

/** What stands on a sheet, besides its cells. Ranges are without the sheet: B2:D9. */
export interface SheetInfo {
  name: string;
  /** What its contents fill; nothing on an empty sheet. */
  used?: string;
  hidden?: boolean;
  /** It is protected, so its cells can't be changed. */
  locked?: boolean;
  tables: { name: string; range: string; totals?: boolean }[];
  charts: { name: string; title?: string; type?: string }[];
  /** Where pivot tables stand. */
  pivots?: string[];
  frozen?: { rows: number; columns: number };
  /** Its filter, and whether that hides rows now. */
  filter?: { range: string; hides: boolean };
}
export interface BookInfo {
  /** Tells the workbook apart from others that are open. */
  id: string;
  name: string;
  sheets: SheetInfo[];
  active: string;
  /** The ranges selected on the active sheet. */
  selected: string[];
  /** Names for ranges, and what they stand for. */
  names?: { name: string; refers: string }[];
  /** Formulas are only worked out when the person asks for it. */
  manual?: boolean;
  /** Dates are counted from 1904. */
  since1904?: boolean;
  /** The sign of the computer’s own currency, which Excel takes $ for in a number format. */
  currency?: string;
  /** Font sizes can only be whole numbers over this connection. */
  wholeSizes?: boolean;
}

/** A line around cells: its kind and its color, such as “thin #BFBFBF”, or none. */
export type Line = string;
/** How cells look. Of a block that is read, all cells have what is said. */
export interface Look {
  /** The code of the number format. */
  number?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  /** A color, or none. */
  fill?: string;
  size?: number;
  font?: string;
  align?: 'left' | 'center' | 'right' | 'general';
  wrap?: boolean;
  /**
   * The outer lines of a range, and those between its rows and its columns. Of a block that is
   * read, without those between them: the lines of each of its cells.
   */
  lines?: Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'rows' | 'columns', Line>>;
}
export type LookKey = keyof Look;

export type ChartType =
  | ('column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter')
  | ('stacked column' | 'stacked bar');
/** A chart to be made. Its ranges are with their sheets. */
export interface ChartSpec {
  type: ChartType;
  title: string;
  labels?: string;
  /** Each with the cell of its name, or the name itself. */
  series: { name?: string; nameAt?: string; values: string }[];
  /** The cell its corner is in, and its size in points. */
  at: string;
  width: number;
  height: number;
}
/** A rule that colors cells by what is in them. */
export interface Rule {
  when:
    | { is: 'below' | 'above' | 'equal' | 'at least' | 'at most'; value: number | string }
    | { is: 'between'; from: number; to: number }
    | { is: 'containing'; text: string }
    | { is: 'duplicate' | 'empty' | 'error' }
    | { is: 'largest' | 'smallest'; count: number }
    /** A formula for the first cell of the range. */
    | { is: 'formula'; formula: string };
  color?: string;
  fill?: string;
  bold?: boolean;
}

/**
 * The rows a filter leaves, by one column, which is counted from 0 in its range: those with one of
 * these texts as they are shown (an empty one for empty cells), or that meet one or two conditions
 * such as >=100 or =*late*.
 */
export interface Filtered {
  column: number;
  values?: string[];
  meets?: string[];
}

/** What is written into a cell. Nothing (null) leaves it as it is, and '' empties it. */
export type Entry = Cell;

/** What a connection to Excel can do, one step at a time. */
export type Step =
  | { do: 'cells'; sheet: string; range: string }
  | { do: 'looks'; sheet: string; range: string; keys: LookKey[] }
  | { do: 'write'; sheet: string; range: string; cells: Entry[][] }
  | { do: 'style'; sheet: string; range: string; look: Look }
  /** The looks of other cells of the sheet, for a range of the same size. */
  | { do: 'likewise'; sheet: string; range: string; from: string }
  /** Column widths: as wide as the contents need (never less than before), or as they were. */
  | { do: 'width'; sheet: string; range: string; to: 'fit' | number[] }
  | { do: 'insert'; sheet: string; range: string; move: 'down' | 'right' }
  | { do: 'delete'; sheet: string; range: string; move: 'up' | 'left' }
  /** Rows by some of their columns, which are counted from 0 in the range. */
  | { do: 'sort'; sheet: string; range: string; by: { column: number; down: boolean }[] }
  | { do: 'addSheet'; name: string; after?: string }
  | { do: 'removeSheet'; name: string }
  | { do: 'renameSheet'; name: string; to: string }
  | { do: 'addTable'; sheet: string; range: string; name?: string; style?: string }
  | { do: 'removeTable'; sheet: string; name: string }
  | { do: 'resizeTable'; sheet: string; name: string; range: string }
  /**
   * The total row of a table, which has this range: Excel puts it in below the table, whatever is
   * there, and takes it out again. Only the columns of the table move.
   */
  | { do: 'totals'; sheet: string; name: string; range: string; on: boolean }
  | { do: 'addChart'; sheet: string; chart: ChartSpec }
  | { do: 'removeChart'; sheet: string; name: string }
  /** Another kind or title for a chart that is there. */
  | { do: 'changeChart'; sheet: string; name: string; type?: ChartType; title?: string }
  | { do: 'addRule'; sheet: string; range: string; rule: Rule }
  | { do: 'removeRule'; sheet: string; range: string; id: string }
  /** What a dropdown in the cells offers, or none. */
  | { do: 'options'; sheet: string; range: string; list: string[] | null }
  | { do: 'freeze'; sheet: string; rows: number; columns: number }
  | { do: 'filter'; sheet: string; range: string | null; by?: Filtered[] }
  | { do: 'select'; sheet: string; range: string };
export type StepKind = Step['do'];

/** Cells as they were read. */
export interface CellsRead {
  values: Cell[][];
  /** The cells with a formula: row and column from 0 in the range, and the formula. */
  formulas: [row: number, column: number, formula: string][];
  /** Number formats, by the ranges that have them. */
  formats: { range: string; code: string }[];
  /** Cells whose formula couldn’t be worked out, in a workbook that is only tried out. */
  unknown?: [row: number, column: number][];
}
/** What a step answers; most say nothing. */
export interface Reply extends Partial<CellsRead> {
  /** Looks, by the ranges that have them. */
  blocks?: { range: string; look: Look }[];
  /** Widths before, one a column. */
  widths?: number[];
  /** What was added: its name, or the id of a rule. */
  name?: string;
  /** What a dropdown offered before, the rows and columns that were frozen, the old filter. */
  list?: string[] | null;
  frozen?: { rows: number; columns: number };
  range?: string | null;
  /** What a chart was before: no kind when it is one that can’t be made here. */
  chart?: { type?: ChartType; title: string };
}

export interface WorkbookAccess {
  overview(): Promise<BookInfo>;
  /**
   * Carries out steps, one after the other, in the workbook with this id. When one can't be
   * carried out, those before it are done, and `failed` says why it stopped.
   */
  run(steps: Step[], book: string): Promise<{ replies: Reply[]; failed?: string }>;
}
