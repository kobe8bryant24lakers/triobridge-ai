import { Grid } from '../../workbook/grid';
import { blocksOn, type BlockInfo } from '../../workbook/profile';
import {
  addressOf,
  columnsOf,
  overlaps,
  parseArea,
  rowsOf,
  sizeOf,
  type Area,
} from '../../workbook/refs';
import type { BookInfo, CellsRead, SheetInfo, Step, WorkbookAccess } from '../../workbook/types';

/** The open workbook as it was read for a request. */
export interface BookRead {
  info: BookInfo;
  /** The cells of each sheet that was read, by its name. */
  grids: Map<string, Grid>;
  blocks: Map<string, BlockInfo[]>;
  /** Sheets of which only the first rows were read, and how many they have. */
  partly: Map<string, number>;
  /** Sheets that weren't read, since the others are large. */
  unread: string[];
}

/** Cells that are read for a request without being asked for, and of one sheet at most. */
const MOST_CELLS = 200_000;
/** Cells that a change to one sheet may need. */
const MOST_OF_ONE = 500_000;

/** Finds a sheet by its name, however it is spelled. */
export function sheetNamed(info: BookInfo, name: string): SheetInfo | undefined {
  const plain = (text: string) => text.normalize('NFKC').trim().toLowerCase();
  return (
    info.sheets.find((sheet) => sheet.name === name) ??
    info.sheets.find((sheet) => plain(sheet.name) === plain(name))
  );
}
/** The ranges that are selected, as they stand on the active sheet. */
export const selectedAreas = ({ info }: Pick<BookRead, 'info'>): Area[] =>
  info.selected.flatMap((range) => parseArea(range, info.active) ?? []);

const usedOf = (sheet: SheetInfo) => (sheet.used ? parseArea(sheet.used, sheet.name) : undefined);
/** Runs steps that only read. */
async function cellsOf(access: WorkbookAccess, info: BookInfo, areas: Area[]): Promise<Grid[]> {
  const steps = areas.map((area): Step => ({
    ...{ do: 'cells', sheet: area.sheet, range: addressOf(area, false) },
  }));
  const { replies, failed } = await access.run(steps, info.id);
  if (failed) throw new Error(failed);
  return replies.map((reply, i) => new Grid(areas[i], reply as CellsRead));
}

/** Reads the workbook: every sheet, as far as they fit, first the active one and those it is about. */
export async function readBook(
  access: WorkbookAccess,
  { words, most = MOST_CELLS }: { words: string; most?: number },
): Promise<BookRead> {
  const info = await access.overview();
  const wanted = words.toLowerCase();
  const rank = (sheet: SheetInfo) =>
    sheet.name === info.active
      ? 0
      : wanted.includes(sheet.name.toLowerCase())
        ? 1
        : sheet.hidden
          ? 3
          : 2;
  const order = [...info.sheets].sort((a, b) => rank(a) - rank(b));
  const read: BookRead = {
    ...{ info, grids: new Map(), blocks: new Map(), partly: new Map(), unread: [] },
  };
  const areas: Area[] = [];
  let room = most;
  for (const sheet of order) {
    const used = usedOf(sheet);
    if (!used) {
      read.grids.set(sheet.name, Grid.empty(sheet.name));
      continue;
    }
    if (room <= 0) {
      read.unread.push(sheet.name);
      continue;
    }
    const rows = Math.floor(room / columnsOf(used));
    const part = rows < rowsOf(used);
    if (part) read.partly.set(sheet.name, used.bottom);
    const area = part ? { ...used, bottom: used.top + Math.max(rows, 1) - 1 } : used;
    room -= sizeOf(area);
    areas.push(area);
  }
  for (const grid of await cellsOf(access, info, areas)) read.grids.set(grid.area.sheet, grid);
  for (const sheet of info.sheets) {
    const grid = read.grids.get(sheet.name);
    if (grid) read.blocks.set(sheet.name, blocksOn(grid, sheet));
  }
  return read;
}

/** The workbook with these sheets read whole: a change is about all of their rows. */
export async function completeSheets(
  access: WorkbookAccess,
  read: BookRead,
  names: string[],
): Promise<BookRead> {
  const missing = read.info.sheets.filter(
    ({ name }) => names.includes(name) && (read.partly.has(name) || read.unread.includes(name)),
  );
  const areas = missing.flatMap((sheet) => {
    const used = usedOf(sheet)!;
    return sizeOf(used) > MOST_OF_ONE ? [] : [used];
  });
  if (!areas.length) return read;
  const next: BookRead = {
    ...read,
    grids: new Map(read.grids),
    blocks: new Map(read.blocks),
    partly: new Map(read.partly),
    unread: read.unread.filter((name) => !areas.some(({ sheet }) => sheet === name)),
  };
  for (const grid of await cellsOf(access, read.info, areas)) {
    const { sheet } = grid.area;
    next.grids.set(sheet, grid);
    next.partly.delete(sheet);
    next.blocks.set(sheet, blocksOn(grid, sheetNamed(read.info, sheet)!));
  }
  return next;
}

/** The block that an area is on, or that a sheet mostly has. */
export function blockAt(read: BookRead, area: Area): BlockInfo | undefined {
  const blocks = read.blocks.get(area.sheet) ?? [];
  return blocks.find((block) => overlaps(block.area, area));
}
