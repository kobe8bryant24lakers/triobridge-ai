import type { Grid } from '../../workbook/grid';
import type { BlockInfo } from '../../workbook/profile';
import { plainWhere, readCondition, readOrder, rowsWhere } from '../../workbook/query';
import {
  addressOf,
  areaNow,
  cellAt,
  columnName,
  columnsOf,
  MOST_COLUMNS,
  MOST_ROWS,
  parseArea,
  rowsOf,
  sheetPrefix,
  type Area,
} from '../../workbook/refs';
import { shiftOf } from '../../workbook/steps';
import type { Step } from '../../workbook/types';
import {
  areaIn,
  blockIn,
  columnIn,
  linesOf,
  needless,
  noneLike,
  refuse,
  stepOn,
  writable,
  type Desk,
  type Fields,
  type Made,
} from './changes';
import { Draft } from './draft';
import { around } from './formula';
import { appended, column, looksAround, set } from './ops-cells';
import { chartNamed } from './ops-made';
import { sheetNamed } from './read';

const gridOf = ({ read }: Desk, sheet: string): Grid =>
  read.grids.get(sheet) ?? refuse(`the sheet “${sheet}” hasn’t been read. Ask for it in read`);
/** Whether a filter hides some of the rows: Excel leaves those out of a sort, and of more. */
function unfiltered({ read }: Desk, sheet: string) {
  if (read.info.sheets.find(({ name }) => name === sheet)?.filter?.hides)
    refuse(
      `a filter on “${sheet}” hides rows. Take it off first: {"op":"view","sheet":"${sheet}","filter":false}`,
    );
}

export function sort(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.table ?? op.range);
  const { body } = block;
  unfiltered(desk, body.sheet);
  writable(desk, body);
  if (rowsOf(body) < 2) refuse('there is only one row');
  const isName = (words: string) => block.columns.some(({ name }) => name === words);
  const keys = [op.by ?? refuse('by is missing')].flat().map((one) => {
    const { name, down } = readOrder(one, isName);
    return { column: columnIn(desk, block, name), down };
  });
  const [around] = looksAround(block);
  if (around)
    refuse(
      `the column ${around.name || columnName(around.column)} is worked out from the rows above it (${around.formula!.text}), so its rows can’t change places`,
    );
  const nameOf = (column: number) =>
    block.columns.find((one) => one.column === column)?.name || columnName(column);
  return {
    kind: 'sort',
    ...{
      area: body,
      by: keys.map(({ column, down }) => ({ name: nameOf(column), down })),
      at: body,
    },
    steps: [
      {
        do: 'sort',
        ...stepOn(body),
        by: keys.map(({ column, down }) => ({ column: column - body.left, down })),
      },
    ],
  };
}

/** Rows next to each other as one area each, for a block or for the whole sheet. */
function areasOf(grid: Grid, block: BlockInfo | undefined, sheet: string, rows: number[]): Area[] {
  const runs: [number, number][] = [];
  for (const row of [...new Set(rows)].sort((a, b) => a - b)) {
    const last = runs[runs.length - 1];
    if (last && last[1] === row - 1) last[1] = row;
    else runs.push([row, row]);
  }
  // What stands beside the block stays where it is.
  const beside =
    block &&
    runs.some(
      ([top, bottom]) =>
        !grid.isFree({ sheet, top, bottom, left: 1, right: block.area.left - 1 }) ||
        !grid.isFree({ sheet, top, bottom, left: block.area.right + 1, right: MOST_COLUMNS }),
    );
  const [left, right] = beside ? [block.area.left, block.area.right] : [1, MOST_COLUMNS];
  return runs.map(([top, bottom]) => ({ sheet, top, bottom, left, right }));
}
/** Takes areas out, the last one first: the others keep their places that way. */
const deletes = (areas: Area[], move: 'up' | 'left'): Step[] =>
  [...areas].reverse().map((area) => ({ do: 'delete', ...stepOn(area), move }));

/** As many separate rows as are taken out at once. */
const MOST_RUNS = 1000;
function rowsOut(desk: Desk, block: BlockInfo | undefined, sheet: string, rows: number[]) {
  unfiltered(desk, sheet);
  const areas = areasOf(gridOf(desk, sheet), block, sheet, rows);
  if (areas.length > MOST_RUNS)
    refuse(`${rows.length} rows in ${areas.length} places are too many for one change`);
  areas.forEach((area) => writable(desk, area));
  if (block?.table && areas.length && rows.length >= rowsOf(block.body))
    refuse(`that would leave no row in the table “${block.table}”`);
  return areas;
}

export function dedupe(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.table ?? op.range);
  const { body, emptyRows, columns } = block;
  const grid = gridOf(desk, body.sheet);
  const by =
    op.by === undefined
      ? columns.map(({ column }) => column)
      : [op.by].flat().map((name) => columnIn(desk, block, name));
  const seen = new Set<string>();
  const again: number[] = [];
  for (let row = body.top; row <= body.bottom; row++) {
    if (emptyRows.includes(row)) continue;
    const key = JSON.stringify(
      by.map((column) => {
        const value = grid.value(row, column);
        return typeof value === 'string'
          ? value.normalize('NFKC').trim().replace(/\s+/g, ' ').toLowerCase()
          : value;
      }),
    );
    if (seen.has(key)) again.push(row);
    seen.add(key);
  }
  if (!again.length)
    needless(
      `no row of ${addressOf(block.area)} comes twice${op.by === undefined ? '' : ` by ${[op.by].flat().join(', ')}`}`,
    );
  const areas = rowsOut(desk, block, body.sheet, again);
  return {
    kind: 'delete',
    what: 'repeated',
    sheet: body.sheet,
    areas,
    at: block.area,
    steps: deletes(areas, 'up'),
  };
}

export function remove(desk: Desk, op: Fields): Made {
  const { read } = desk;
  // A sheet goes only where nothing but the sheet is named.
  if (op.sheet !== undefined && Object.keys(op).every((name) => ['op', 'sheet'].includes(name))) {
    const sheet =
      sheetNamed(read.info, String(op.sheet)) ?? refuse(`there is no sheet “${String(op.sheet)}”`);
    if (read.info.sheets.filter(({ hidden }) => !hidden).length < 2)
      refuse('a workbook has to keep a sheet');
    return { kind: 'drop', name: sheet.name, steps: [{ do: 'removeSheet', name: sheet.name }] };
  }
  if (op.chart !== undefined) {
    if (op.series !== undefined || op.values !== undefined)
      refuse(
        'a line of a chart can’t be taken out by itself. Make a new chart, with the lines to keep in values',
      );
    const { sheet, name, title } = chartNamed(desk, op, op.chart);
    return {
      kind: 'unchart',
      sheet,
      name,
      called: title || name,
      steps: [{ do: 'removeChart', sheet, name }],
    };
  }
  if (op.columns !== undefined) {
    const block =
      op.table === undefined && op.range === undefined
        ? undefined
        : blockIn(desk, op.table ?? op.range);
    const areas = [op.columns].flat().map((one): Area => {
      const own =
        block ??
        (typeof one === 'string' && !/[:!]|^\$?[A-Z]{1,3}$/i.test(one)
          ? blockIn(desk, undefined)
          : undefined);
      const plain =
        typeof one === 'string' &&
        /^\$?[A-Z]{1,3}$/i.test(one) &&
        !own?.columns.some(({ name }) => name === one)
          ? `${one}:${one}`
          : one;
      const number = own && !/[:!]/.test(String(plain)) ? columnIn(desk, own, one) : undefined;
      const area = number
        ? { ...own!.area, left: number, right: number }
        : areaIn(
            desk,
            own && /^[^!]+$/.test(String(plain)) ? sheetPrefix(own.area.sheet) + plain : plain,
            'columns',
          );
      const { sheet, left, right } = area;
      const others = (read.blocks.get(sheet) ?? []).filter(
        (one) => one !== own && one.area.left <= right && one.area.right >= left,
      );
      return own && others.length
        ? { ...own.area, left, right }
        : { sheet, top: 1, bottom: MOST_ROWS, left, right };
    });
    areas.forEach((area) => writable(desk, area));
    areas.sort((a, b) => a.left - b.left);
    return {
      kind: 'delete',
      what: 'columns',
      sheet: areas[0].sheet,
      areas,
      steps: deletes(areas, 'left'),
    };
  }
  const rows = op.rows;
  if (typeof rows === 'string' && /^(?:empty|blank)/i.test(rows)) {
    const block = blockIn(desk, op.table ?? op.range ?? op.sheet);
    if (!block.emptyRows.length) needless(`there is no empty row in ${addressOf(block.area)}`);
    const areas = rowsOut(desk, block, block.area.sheet, block.emptyRows);
    return {
      kind: 'delete',
      what: 'empty',
      sheet: block.area.sheet,
      areas,
      at: block.area,
      steps: deletes(areas, 'up'),
    };
  }
  if (op.where !== undefined) {
    const block = blockIn(desk, op.table ?? op.range ?? op.sheet);
    // Without a condition that would be all rows.
    if (!plainWhere(op.where).length) refuse('where has to say which rows go');
    const found = rowsWhere(gridOf(desk, block.area.sheet), block, readCondition(op.where, block));
    if (!found.length) noneLike(desk, block, op.where);
    const areas = rowsOut(desk, block, block.area.sheet, found);
    const words = JSON.stringify(op.where);
    return {
      kind: 'delete',
      what: 'rows',
      sheet: block.area.sheet,
      areas,
      words,
      at: block.area,
      steps: deletes(areas, 'up'),
    };
  }
  if (rows === undefined) return refuse('it needs rows, columns, where or sheet');
  const given = [rows].flat().map((one) => {
    const text = typeof one === 'number' ? `${one}:${one}` : String(one);
    const sheet = op.sheet === undefined ? '' : `'${String(op.sheet).replace(/'/g, "''")}'!`;
    return areaIn(
      desk,
      /!/.test(text) ? text : `${sheet}${/^\d+$/.test(text) ? `${text}:${text}` : text}`,
      'rows',
    );
  });
  const { sheet } = given[0];
  if (given.some((area) => area.sheet !== sheet)) refuse('rows of one sheet at a time');
  const all = given.flatMap(({ top, bottom }) =>
    Array.from({ length: Math.min(bottom - top + 1, 100_000) }, (_, i) => top + i),
  );
  const blocks = read.blocks.get(sheet) ?? [];
  const block = blocks.find(
    ({ area }) =>
      all.every((row) => row >= area.top && row <= area.bottom) &&
      (op.table !== undefined || blocks.length > 1),
  );
  const areas = rowsOut(desk, block, sheet, all);
  return { kind: 'delete', what: 'rows', sheet, areas, steps: deletes(areas, 'up') };
}

/** Names of a column that only counts the rows. */
const NUMBERS = /^\s*(?:序号?|编号|行号|#|no\.?|nr\.?|index|row(?: (?:no\.?|number))?)\s*$/i;
export function insert(desk: Desk, op: Fields): Made {
  const { read, shifts } = desk;
  const columns = op.rows === undefined;
  if (columns && op.columns === undefined) refuse('it needs rows or columns');
  const shown =
    linesOf(op, read.info.active) ?? refuse('rows can be like 5:6, and columns like C:D');
  const known = sheetNamed(read.info, shown.sheet) ?? refuse(`there is no sheet “${shown.sheet}”`);
  const { name: sheet } = known;
  const inside = (value: unknown): unknown[] =>
    typeof value === 'object' && value !== null ? Object.values(value).flatMap(inside) : [value];
  const isFilled = inside(op.values).some((one) => ![undefined, null, ''].includes(one as null));
  const given = isFilled && Array.isArray(op.values) ? op.values : [];
  // Before the line that was called so when the model saw it. As many rows as there are values for:
  // models count them loosely.
  const plain = given.every((one) => typeof one !== 'object' || one === null);
  const lines = columns
    ? columnsOf(shown)
    : given.length
      ? plain
        ? 1
        : given.length
      : rowsOf(shown);
  const first = columns
    ? { ...shown, sheet, right: shown.left }
    : { ...shown, sheet, bottom: shown.top };
  const now =
    areaNow(first, shifts) ?? refuse('another change of this answer deletes the line there');
  const own = writable(
    desk,
    columns ? { ...now, right: now.left + lines - 1 } : { ...now, bottom: now.top + lines - 1 },
  );
  // Numbers for the rows, given as a row above the names: that is a column at the front.
  const cells = given.flatMap((row) => inside(row)).filter((one) => one !== null && one !== '');
  const [number] = cells;
  const under = (read.blocks.get(sheet) ?? []).find(({ header }) => header === own.top);
  if (!columns && under && cells.length === 1 && typeof number === 'string' && NUMBERS.test(number))
    return column(desk, {
      ...{ table: addressOf(under.area), name: number.trim(), at: 'front' },
      formula: `=ROW()-${under.header}`,
    });
  // The numbers themselves, once there is a column for them.
  const isCount = cells.length === 1 && /^\s*[=＝]\s*ROW\s*\(/i.test(String(number));
  if (!columns && isCount) {
    const all = (read.blocks.get(sheet) ?? []).flatMap((block) => block.columns);
    if (all.some(({ name }) => NUMBERS.test(name))) needless('its rows are numbered already');
  }
  // Among the rows of a table, or right after the last one, they belong to it: they get its
  // formulas, and its sums take them in.
  const over =
    !columns && given.length && !op.sets
      ? (read.blocks.get(sheet) ?? []).find(
          ({ body, header }) =>
            header !== undefined && own.top >= body.top && own.top <= body.bottom + 1,
        )
      : undefined;
  if (over) return appended(desk, over, given, own.top);
  // Where nothing stands below there is nothing to make room for: they go where they are said to.
  const below = { ...own, bottom: MOST_ROWS, left: 1, right: MOST_COLUMNS };
  if (!columns && isFilled && !op.sets && (read.grids.get(sheet)?.isFree(below) ?? true))
    return set(desk, { range: addressOf(cellAt(sheet, own.top, 1)), values: op.values });
  const step: Step = { do: 'insert', ...stepOn(own), move: columns ? 'right' : 'down' };
  const shift = shiftOf(step)!;
  // With what goes into them, in the columns of the table there.
  const block = (read.blocks.get(sheet) ?? []).find(({ area }) =>
    columns
      ? own.left >= area.left && own.left <= area.right + 1
      : own.top >= area.top && own.top <= area.bottom + 1,
  );
  const by = columns ? own.left - shown.left : own.top - shown.top;
  const sets = ((op.sets as Fields[]) ?? []).map((one): Fields => {
    const area = parseArea(String(one.range ?? one.cell), sheet)!;
    const there = columns
      ? { ...area, left: area.left + by, right: area.right + by }
      : { ...area, top: area.top + by, bottom: area.bottom + by };
    return { ...one, range: addressOf(there) };
  });
  // A list for one column goes down, with its name first.
  const isDown = columns && lines === 1 && plain && given.length > 1;
  if (isDown && block?.header !== undefined && [null, undefined, ''].includes(given[0] as null))
    refuse('the first value is the name of the column, and it is empty');
  if (isFilled)
    sets.unshift({
      range: addressOf({
        ...cellAt(sheet, own.top, own.left),
        ...(columns ? { top: block?.area.top ?? 1, bottom: block?.area.top ?? 1 } : {}),
        ...(columns ? {} : { left: block?.area.left ?? 1, right: block?.area.left ?? 1 }),
      }),
      values: isDown ? given.map((one) => [one]) : op.values,
    });
  if (!sets.length) return { kind: 'insert', area: own, at: own, steps: [step] };
  // They are written once the lines are there, which are called what the model calls them.
  const after = new Draft(read, []);
  after.make([step]);
  const moved: Desk = { ...desk, read: after.read, shifts: [] };
  const filled = sets.map((one) => {
    const change = set(moved, one);
    return {
      ...change,
      steps: change.steps.map((written) =>
        written.do === 'write'
          ? {
              ...written,
              cells: written.cells.map((row) =>
                row.map((entry) =>
                  typeof entry === 'string' && entry.startsWith('=')
                    ? around(entry, sheet, [...shifts, shift], own)
                    : entry,
                ),
              ),
            }
          : written,
      ),
    };
  });
  const area = filled.reduce(
    (all, one): Area => ({
      sheet,
      top: Math.min(all.top, one.area.top),
      left: Math.min(all.left, one.area.left),
      bottom: Math.max(all.bottom, one.area.bottom),
      right: Math.max(all.right, one.area.right),
    }),
    filled[0].area,
  );
  return {
    kind: 'rows',
    ...{ area, at: area, entries: filled.flatMap((one) => one.entries) },
    steps: [step, ...filled.flatMap((one) => one.steps)],
  };
}
