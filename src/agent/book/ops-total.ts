import { kept } from '../../workbook/numbers';
import { CODES, type BlockInfo, type Column } from '../../workbook/profile';
import { columnNamed, readShow } from '../../workbook/query';
import {
  addressOf,
  cellAt,
  columnName,
  overlaps,
  referencesIn,
  rowsOf,
  shifted,
  type Area,
} from '../../workbook/refs';
import type { Entry, Look, Step } from '../../workbook/types';
import {
  areaIn,
  blockIn,
  fieldsOf,
  needless,
  refuse,
  stepOn,
  writable,
  type Desk,
  type Fields,
  type Made,
} from './changes';
import { formulaFor, formulaIn } from './formula';
import { fit, gridOf, looksAround, numberStep, roomFor } from './ops-cells';
import { word } from './words';

// The row of totals below a table.

export const TOTAL: Look = { bold: true, lines: { top: 'thin #7F8AA3' } };
/** The number format of a count, whatever it counts. */
const COUNTED = '#,##0';
const LABEL =
  /^\s*(?:(?:grand|sub)[\s-]*)?totals?\s*[:：]?\s*$|^\s*(?:合\s*[计計]|[总總]\s*[计計]|[总總]\s*和)\s*[:：]?\s*$/i;

/** What a figure is called, and what works it out; in a native table for the rows that are shown. */
const FIGURES = {
  sum: { called: ['合计', 'Total'], by: 'SUM', code: 109 },
  average: { called: ['平均', 'Average'], by: 'AVERAGE', code: 101 },
  count: { called: ['数量', 'Count'], by: 'COUNTA', code: 103 },
  min: { called: ['最小值', 'Lowest'], by: 'MIN', code: 105 },
  max: { called: ['最大值', 'Highest'], by: 'MAX', code: 104 },
} as const;
type As = keyof typeof FIGURES;
/** What stands under a column. A rate is worked out from the totals, as it is in the rows. */
interface Figure {
  column: number;
  as: As | 'rate';
}

/** Something divided by a cell of its row, and what else can’t be added up. */
const RATE = /\/\s*\(*\s*\$?[A-Z]{1,3}\$?\d/i;
const NO_AMOUNT = /^=\s*(?:AVERAGE|MAX|MIN|RANK(?:\.\w+)?|ROW|YEAR|MONTH|DAY|WEEK\w*)\s*\(/i;
const SHARE = /%|率\s*$|占比|比例|\b(?:rate|ratio|percent(?:age)?)\b/i;
const PERIOD = /^\s*(?:year|quarter|month|week|day|row|年份?|季度|月份?|日|周)\s*$/i;
/** Names of figures of one thing. Where there is nothing else to add up, they are amounts as well. */
const SINGLE =
  /\b(?:price|average|avg|mean|median|score|rating|rank|age|temperature)\b|\bunit\s+cost\b|\bper\s+(?:unit|item|piece|person|head|hour)\b|单价|价格|均价|售价|平均|评分|得分|分数|排名|名次|年龄|温度/i;
const AMOUNT = /\btotal\b|\bamount\b|合计|总|金额/i;

/** Whether the numbers of a column go up by one from row to row, as those that count them do. */
function counts(desk: Desk, { body }: BlockInfo, column: number): boolean {
  const grid = gridOf(desk, body.sheet);
  if (rowsOf(body) < 3) return false;
  for (let row = body.top + 1; row <= body.bottom; row++)
    if (grid.value(row, column) !== Number(grid.value(row - 1, column)) + 1) return false;
  return true;
}
/** The columns whose numbers mean something when they are added up. */
function amounts(desk: Desk, block: BlockInfo): Column[] {
  const running = looksAround(block);
  const all = block.columns.filter((one) => {
    const { name, kind, sum, formats, formula, min = 0, max = 0, column } = one;
    if (kind !== 'number' || sum === undefined || running.includes(one)) return false;
    if ([CODES, PERIOD, SHARE].some((no) => no.test(name)) || /%/.test(formats[0]?.[0] ?? ''))
      return false;
    if (formula && (RATE.test(formula.text) || NO_AMOUNT.test(formula.text))) return false;
    // The first column may number the rows, or name the years.
    const areYears = min >= 1900 && max <= 2100 && Number.isInteger(sum);
    return column > block.area.left || !(areYears || counts(desk, block, column));
  });
  const rather = all.filter(({ name }) => !SINGLE.test(name) || AMOUNT.test(name));
  return rather.length ? rather : all;
}

/** The formula of a rate for the totals in `row`, where all that it needs is summed there. */
function rateOf(
  { area }: BlockInfo,
  { formula }: Column,
  row: number,
  sums: number[],
): string | undefined {
  if (!formula || !RATE.test(formula.text)) return undefined;
  const own = shifted(formula.text, row - formula.row, 0);
  const needs = referencesIn(own, area.sheet).filter(
    (one) => one.sheet === area.sheet && one.top === row && one.bottom === row,
  );
  return needs.length && needs.every(({ left }) => sums.includes(left)) ? own : undefined;
}
/** Whether the totals are, or would be, the total row of a native table. */
const isNative = ({ table, total, native }: BlockInfo) =>
  table !== undefined && (total === undefined || total <= native!.bottom);
const formulaOf = (block: BlockInfo, column: number, as: As): string => {
  const own = addressOf({ ...block.body, left: column, right: column }, false);
  const { by, code } = FIGURES[as];
  return isNative(block) ? `=SUBTOTAL(${code},${own})` : `=${by}(${own})`;
};

/** What is asked for, or the sums that suggest themselves, with the rates that follow from them. */
function figuresOf(desk: Desk, block: BlockInfo, show: unknown): Figure[] {
  const { columns, total, body } = block;
  if (show === undefined || show === null) {
    const sums = amounts(desk, block).map(({ column }): Figure => ({ column, as: 'sum' }));
    const summed = sums.map(({ column }) => column);
    const rates = columns.flatMap((one): Figure[] =>
      rateOf(block, one, total ?? body.bottom + 1, summed)
        ? [{ column: one.column, as: 'rate' }]
        : [],
    );
    return [...sums, ...rates].sort((a, b) => a.column - b.column);
  }
  const all = [show].flat().map((one): Figure => {
    const named = columnNamed(block, one);
    const own = columns.find(({ column }) => column === named);
    if (own) return { column: own.column, as: RATE.test(own.formula?.text ?? '') ? 'rate' : 'sum' };
    const { as, column = block.area.left } = readShow(one, block) ?? {};
    if (as === 'distinct') return refuse('a total row has sum, average, count, min and max');
    return as
      ? { column, as }
      : refuse(
          `${JSON.stringify(one)} says nothing. Write it like "sum Revenue" or "average Price". The columns are ${columns.map(({ name }, i) => name || columnName(block.area.left + i)).join(', ')}`,
        );
  });
  return all.filter(
    ({ column, as }, i) => all.findIndex((one) => one.column === column && one.as === as) === i,
  );
}
/** Texts that look like numbers are left out by a sum, and nobody sees it. */
function checkTexts({ columns, area }: BlockInfo, figures: Figure[]) {
  for (const { column, as } of figures) {
    const own = columns.find((one) => one.column === column)!;
    if (as === 'count' || as === 'rate') continue;
    if (own.numbersAsText.length)
      refuse(
        `${own.numbersAsText.length} of the numbers in ${own.name || columnName(column)} are texts, such as ${addressOf(cellAt(area.sheet, own.numbersAsText[0], column))}, and a formula would leave them out. Put them right with clean first`,
      );
    if (own.sum === undefined && own.kind !== 'date')
      refuse(`there are no numbers in ${own.name || columnName(column)}`);
  }
}
/** Formulas that take whole columns, and would count the figures of the row as well. */
function checkOthers({ read }: Desk, { body, area }: BlockInfo, cells: Area[]) {
  const found: string[] = [];
  for (const [sheet, grid] of read.grids) {
    if (!grid.formulas) continue;
    const { top, left, bottom, right } = grid.area;
    for (let row = top; row <= bottom; row++)
      for (let column = left; column <= right; column++) {
        const formula = grid.formula(row, column);
        if (
          !formula ||
          !/\b(?:SUM|SUBTOTAL|AVERAGE|MEDIAN|COUNTA?|MAX|MIN|LARGE|SMALL)\s*\(/i.test(formula)
        )
          continue;
        const takes = referencesIn(formula, sheet).some(
          (one) => overlaps(one, body) && cells.some((cell) => overlaps(one, cell)),
        );
        if (takes) found.push(`${addressOf(cellAt(sheet, row, column))} ${formula}`);
      }
  }
  if (!found.length) return;
  const column = addressOf({
    ...body,
    sheet: area.sheet,
    right: cells[0].left,
    left: cells[0].left,
  });
  refuse(
    `${found.slice(0, 5).join('; ')}${found.length > 5 ? ` and ${found.length - 5} more` : ''} would count the total as well. Give ${found.length > 1 ? 'them' : 'it'} the rows of the table alone first with set, such as ${column}`,
  );
}

/** The names of the columns that figures are of. */
const namesOf = ({ columns }: BlockInfo, figures: Figure[]) =>
  columns
    .filter(({ column }) => figures.some((one) => one.column === column))
    .map(({ name, column }) => name || columnName(column));
/** Rows of figures below a table and what is under it already, with room for them. */
function below(desk: Desk, block: BlockInfo, rows: Entry[][], figures: Figure[][]): Made[] {
  const { area, body, total } = block;
  const table = isNative(block) ? block.table : undefined;
  const grid = gridOf(desk, area.sheet);
  const top = area.bottom + 1;
  const own = writable(desk, { ...area, top, bottom: area.bottom + rows.length });
  const lineAt = (r: number): Area => ({ ...own, top: top + r, bottom: top + r });
  const cells = figures.flatMap((all, r) =>
    all.map((one) => ({ ...one, at: cellAt(own.sheet, top + r, one.column) })),
  );
  checkOthers(
    desk,
    block,
    cells.map(({ at }) => at),
  );
  const room = roomFor(grid, own);
  const insert: Step[] = room ? [{ do: 'insert', ...stepOn(room), move: 'down' }] : [];
  const numbers = cells.flatMap(({ at, column, as }): Step[] => {
    const code = as === 'count' ? COUNTED : grid.format(body.bottom, column);
    return (table || as === 'count') && code !== 'General' ? [numberStep(at, code)] : [];
  });
  const change = {
    ...{ kind: 'total' as const, area: own, at: own, entries: rows },
    of: namesOf(block, figures.flat()),
  };
  if (table)
    return [
      ...(room ? [{ kind: 'insert' as const, area: room, at: room, steps: insert }] : []),
      {
        ...change,
        steps: [
          { do: 'totals', sheet: own.sheet, name: table, on: true },
          ...numbers,
          // Excel puts figures of its own into the row.
          { do: 'write', ...stepOn(own), cells: rows.map((row) => row.map((one) => one ?? '')) },
          fit(own),
        ],
      },
    ];
  const from = addressOf({ ...own, top: body.bottom, bottom: body.bottom }, false);
  return [
    {
      ...change,
      steps: [
        ...insert,
        ...rows.map((_, r): Step => ({ do: 'likewise', ...stepOn(lineAt(r)), from })),
        { do: 'style', ...stepOn(own), look: total === undefined ? TOTAL : { bold: true } },
        ...numbers,
        { do: 'write', ...stepOn(own), cells: rows },
        fit(own),
      ],
    },
  ];
}
/** What a row of totals lacks. */
function filled(desk: Desk, block: BlockInfo, row: number, figures: Figure[]): Made[] {
  const { area, columns, body } = block;
  const grid = gridOf(desk, area.sheet);
  const news = figures.filter(({ column }) => grid.isEmpty(row, column));
  if (!news.length) return [];
  const there = columns.filter(({ column }) => figureIn(grid.formula(row, column)) === 'sum');
  const near = there[there.length - 1]?.column;
  const sums = [...there, ...news.filter(({ as }) => as === 'sum')].map(({ column }) => column);
  const own = writable(desk, { ...area, top: row, bottom: row });
  const entries = [
    columns.map((one): Entry => {
      const figure = news.find(({ column }) => column === one.column);
      if (!figure) return null;
      // The same way as those that are there, where that is about this column then.
      const like =
        figure.as === 'sum' && near !== undefined
          ? shifted(grid.formula(row, near)!, 0, one.column - near)
          : '';
      return referencesIn(like, area.sheet)[0]?.left === one.column
        ? like
        : figureFor(block, figure, row, sums);
    }),
  ];
  const numbers = news.flatMap(({ column, as }): Step[] => {
    const code = as === 'count' ? COUNTED : grid.format(body.bottom, column);
    return grid.format(row, column) === 'General' && code !== 'General'
      ? [numberStep(cellAt(area.sheet, row, column), code)]
      : [];
  });
  return [
    {
      ...{ kind: 'total', area: own, at: own, entries, of: namesOf(block, news) },
      steps: [...numbers, { do: 'write', ...stepOn(own), cells: entries }, fit(own)],
    },
  ];
}
/** The formula of a figure in a row where these columns are summed. */
function figureFor(block: BlockInfo, { column, as }: Figure, row: number, sums: number[]): string {
  if (as !== 'rate') return formulaOf(block, column, as);
  const own = block.columns.find((one) => one.column === column)!;
  return rateOf(block, own, row, sums) ?? formulaOf(block, column, 'average');
}

export const total = (desk: Desk, op: Fields): Made[] =>
  totalOf(desk, blockIn(desk, op.table ?? op.range ?? op.data ?? op.to), op);
function totalOf(desk: Desk, block: BlockInfo, op: Fields): Made[] {
  const { columns, area, body } = block;
  const table = isNative(block) ? block.table : undefined;
  const grid = gridOf(desk, area.sheet);
  const figures = figuresOf(desk, block, op.show);
  if (!figures.length)
    refuse(
      `no column of ${addressOf(area)} has numbers that add up. Name what is wanted in show, such as ["average Price"]`,
    );
  checkTexts(block, figures);
  // Two figures of one column can’t stand in one row.
  const twice = figures.some(
    ({ column }, i) => figures.findIndex((one) => one.column === column) < i,
  );
  const kindOf = ({ as }: Figure): As => (as === 'rate' ? 'sum' : as);
  const kinds = [...new Set(figures.map(kindOf))];
  const lines =
    twice || (block.total && !table)
      ? kinds.map((kind) => figures.filter((one) => kindOf(one) === kind))
      : [figures];
  if (table && lines.length > 1)
    refuse(
      `“${table}” is a native table, which has one total row, with one figure for each column`,
    );
  // Rows that are there already get what they lack.
  const there = Array.from({ length: area.bottom - body.bottom }, (_, i) => body.bottom + 1 + i);
  const rowWith = (kind: As) =>
    there.find((row) => columns.some((one) => figureIn(grid.formula(row, one.column)) === kind)) ??
    (table || kind === 'sum' ? there[0] : undefined);
  const old = lines.map((line) => rowWith(kindOf(line[0])));
  const changes = lines.flatMap((line, i) =>
    old[i] === undefined ? [] : filled(desk, block, old[i]!, line),
  );
  const news = lines.filter((_, i) => old[i] === undefined);
  if (!news.length)
    return changes.length
      ? changes
      : needless(
          `${addressOf(area)} has its totals already, in row ${there[0]}. Change one of its cells with set`,
        );
  const heads = columns.map(({ name }) => name);
  const rows = news.map((line, r) => {
    const row = area.bottom + 1 + r;
    const sums = line.filter(({ as }) => as === 'sum').map(({ column }) => column);
    const entries = columns.map(({ column }): Entry => {
      const figure = line.find((one) => one.column === column);
      return figure ? figureFor(block, figure, row, sums) : null;
    });
    const same = line.every((one) => kindOf(one) === kindOf(line[0])) ? kindOf(line[0]) : 'sum';
    const label = !r && typeof op.label === 'string' ? op.label.trim() : '';
    // It stands at the beginning, where there is room for it.
    const free = entries.slice(0, 2).indexOf(null);
    if (free >= 0) entries[free] = kept(label || word(FIGURES[same].called, heads));
    return entries;
  });
  return [...changes, ...below(desk, block, rows, news)];
}

/** Numbers of the function SUBTOTAL, with and without hidden rows. */
const CODE_OF: Record<number, As> = { 9: 'sum', 1: 'average', 3: 'count', 4: 'max', 5: 'min' };
/** The figure that a formula works out, when it is a plain one. */
function figureIn(formula: string | undefined): As | undefined {
  const [, name = '', code] =
    /^=\s*(SUM|AVERAGE|COUNTA|MAX|MIN|SUBTOTAL)\s*\(\s*(?:(\d+)\s*,)?[^,()]+\)\s*$/i.exec(
      formula ?? '',
    ) ?? [];
  if (/^subtotal$/i.test(name)) return CODE_OF[Number(code) % 100];
  return (Object.keys(FIGURES) as As[]).find((as) => FIGURES[as].by === name.toUpperCase());
}
/** The table that ends right above some cells, and where they begin. */
function tableOver(desk: Desk, op: Fields, rows: unknown[]) {
  if (!rows.every(Array.isArray)) return undefined;
  const { sheet, top, left, right } = areaIn(desk, op.range ?? op.cell);
  const width = Math.max(...(rows as unknown[][]).map((row) => row.length));
  if (right > left && right - left + 1 !== width) return undefined;
  const block = desk.read.blocks
    .get(sheet)
    ?.find(
      ({ area }) => area.bottom === top - 1 && area.left <= left && area.right > left + width - 2,
    );
  return block && { block, left };
}
/**
 * Totals that come as more rows of a table, or as the cells right below it. As rows like the
 * others they would be sorted, and added up with them.
 */
export function givenAsTotal(desk: Desk, op: Fields): Made[] | undefined {
  const added = op.op === 'append';
  const given = added ? (op.rows ?? op.row) : op.values;
  if (typeof given !== 'object' || given === null) return undefined;
  const nested =
    Array.isArray(given) && given.some((one) => typeof one === 'object' && one !== null);
  const all: unknown[] = nested ? given : [given];
  const found: { block: BlockInfo; left?: number } | undefined = added
    ? { block: blockIn(desk, op.table ?? op.range ?? op.to) }
    : tableOver(desk, op, all);
  if (!found) return undefined;
  const { block } = found;
  const { columns, area, body } = block;
  const table = isNative(block) ? block.table : undefined;
  const { left = area.left } = found;
  const own = { ...area, top: area.bottom + 1, bottom: area.bottom + all.length };
  const rows = all.map((row) =>
    columns.map(({ column }): unknown =>
      Array.isArray(row)
        ? row[column - left]
        : Object.entries(fieldsOf(row)).find(([name]) => columnNamed(block, name) === column)?.[1],
    ),
  );
  const isEmpty = (value: unknown) => value === undefined || value === null || value === '';
  const formulaAt = (value: unknown) =>
    typeof value === 'string' && /^\s*[=＝]/.test(value)
      ? formulaIn(desk, value, area.sheet, own)
      : undefined;
  /** What a cell works out, and of which column. */
  const figureAt = (value: unknown): (Figure & { as: As }) | undefined => {
    const formula = formulaAt(value);
    const as = figureIn(formula);
    const of =
      as &&
      referencesIn(formula!, area.sheet).find(
        (one) => one.sheet === area.sheet && one.left === one.right && overlaps(one, body),
      );
    return as && of && { column: of.left, as };
  };
  const isNamed = (row: unknown[]) => LABEL.test(String(row.find((one) => !isEmpty(one)) ?? ''));
  const areTotals = rows.map(
    (row) => isNamed(row) || row.some((value, i) => figureAt(value)?.column === columns[i].column),
  );
  if (!areTotals.includes(true)) return undefined;
  if (areTotals.includes(false)) {
    if (!added) return undefined;
    refuse('totals aren’t rows of the table. Add them with {"op":"total"}');
  }
  if (block.total !== undefined && (table || rows.some(isNamed)))
    return added
      ? refuse(`there is a total row already, in row ${block.total}. Change its cells with set`)
      : undefined;
  if (table && rows.length > 1) refuse(`“${table}” is a native table, which has one total row`);
  const figures: Figure[][] = [];
  const entries = rows.map((row, r) => {
    const line: Figure[] = [];
    figures.push(line);
    const cells: Entry[] = row.map(() => null);
    const put = (column: number, entry: Entry, as?: Figure['as']) => {
      cells[column - area.left] = entry;
      if (as) line.push({ column, as });
    };
    row.forEach((value, i) => {
      const { column, kind } = columns[i];
      const formula = formulaAt(value);
      const figure = figureAt(value);
      // It stands below what it adds up, wherever a model that counts badly has put it.
      if (figure) put(figure.column, formulaOf(block, figure.column, figure.as), figure.as);
      else if (isEmpty(value) || cells[i] !== null) return;
      else if (formula !== undefined)
        put(column, formulaFor(desk, formula, cellAt(area.sheet, own.top + r, column)), 'rate');
      else if (typeof value !== 'number') put(column, kept(String(value).trim()));
      else if (!isNamed(row)) put(column, value);
      else {
        // A sum that was worked out in the head is a formula all the same.
        const same = columns.find(({ sum }) => sum !== undefined && Math.abs(sum - value) < 0.01);
        const of = same?.column ?? (kind === 'number' ? column : undefined);
        if (of !== undefined) put(of, formulaOf(block, of, 'sum'), 'sum');
      }
    });
    return cells;
  });
  // Nothing but the word: what adds up is found here.
  const [[label]] = entries.map((row) => row.filter((one) => one !== null));
  if (!figures.flat().length) return totalOf(desk, block, { label });
  checkTexts(block, figures.flat());
  return below(desk, block, entries, figures);
}
