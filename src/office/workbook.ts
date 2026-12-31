// The open workbook through Office.js, for the pane inside Excel. What is done is worked out
// elsewhere (agent/book): here each step is only carried out, and says what was there before.
import { t } from '../i18n';
import { blocksOf } from '../workbook/blocks';
import { withOwnSign } from '../workbook/numbers';
import {
  addressOf,
  columnsOf,
  inR1C1,
  MOST_COLUMNS,
  MOST_ROWS,
  parseArea,
  rowsOf,
  sizeOf,
  type Area,
} from '../workbook/refs';
import type {
  BookInfo,
  Cell,
  ChartSpec,
  ChartType,
  Look,
  LookKey,
  Reply,
  Rule,
  SheetInfo,
  Step,
  WorkbookAccess,
} from '../workbook/types';

/** What this needs of Excel: older versions keep the single actions. */
export const NEEDED_API = '1.9';
const has = (version: string) => Office.context.requirements.isSetSupported('ExcelApi', version);

/** As many cells as go over in one go. */
const AT_ONCE = 10_000;
/** The pane belongs to one workbook: no other can be in front of it. */
const ID = 'pane';
/** The sign of the computer’s currency, which Excel says $ for in the formats of cells. */
let ownSign: string | undefined;

const CHARTS: Record<ChartType, `${Excel.ChartType}`> = {
  column: 'ColumnClustered',
  bar: 'BarClustered',
  line: 'Line',
  area: 'Area',
  pie: 'Pie',
  doughnut: 'Doughnut',
  scatter: 'XYScatter',
  'stacked column': 'ColumnStacked',
  'stacked bar': 'BarStacked',
};
const chartType = (type: string): ChartType | undefined =>
  type === 'LineMarkers'
    ? 'line'
    : (Object.keys(CHARTS) as ChartType[]).find((one) => CHARTS[one] === type);

const local = (address: string) => address.slice(address.lastIndexOf('!') + 1).replace(/\$/g, '');
/** Rows of an area, so many cells at a time. */
function* partsOf(area: Area): Generator<Area> {
  const rows = Math.max(1, Math.floor(AT_ONCE / columnsOf(area)));
  for (let { top } = area; top <= area.bottom; top += rows)
    yield { ...area, top, bottom: Math.min(area.bottom, top + rows - 1) };
}
/** Column widths: Excel says points here, and shows characters of 7 pixels. */
const toPoints = (characters: number) => (characters * 7 + 5) * 0.75;
const toCharacters = (points: number) => (points / 0.75 - 5) / 7;

async function overview(): Promise<BookInfo> {
  return Excel.run({ delayForCellEdit: true }, async (context) => {
    const { workbook } = context;
    const { worksheets, names, application } = workbook;
    workbook.load('name');
    worksheets.load('items/name,items/visibility');
    names.load('items/name,items/formula,items/visible,items/type');
    application.load('calculationMode');
    const culture = has('1.17') ? application.cultureInfo.numberFormat : undefined;
    culture?.load('currencySymbol');
    const active = worksheets.getActiveWorksheet();
    active.load('name');
    await context.sync();
    const sign: unknown = culture?.currencySymbol;
    ownSign = typeof sign === 'string' && sign ? sign : undefined;
    const found = worksheets.items.map((sheet) => {
      const used = sheet.getUsedRangeOrNullObject(true);
      used.load('address');
      sheet.protection.load('protected');
      sheet.tables.load('items/name,items/showTotals');
      sheet.charts.load('items/name,items/chartType,items/title/text');
      sheet.pivotTables.load('items/name');
      const frozen = sheet.freezePanes.getLocationOrNullObject();
      frozen.load('address');
      sheet.autoFilter.load('enabled,isDataFiltered');
      const filter = sheet.autoFilter.getRangeOrNullObject();
      filter.load('address');
      return { sheet, used, frozen, filter };
    });
    await context.sync();
    const more = found.map(({ sheet }) => ({
      tables: sheet.tables.items.map((table) => {
        const range = table.getRange();
        range.load('address');
        return { table, range };
      }),
      pivots: sheet.pivotTables.items.map((pivot) => {
        const range = pivot.layout.getRange();
        range.load('address');
        return range;
      }),
    }));
    await context.sync();
    // With a chart selected there are no cells.
    let selected: string[] = [];
    try {
      const ranges = workbook.getSelectedRanges();
      ranges.load('address');
      await context.sync();
      // A sheet’s name may have a comma, too.
      const each = ranges.address.matchAll(/(?:(?:'(?:[^']|'')+'|[^',!]+)!)?([^,]+)/g);
      selected = [...each].map(([, cells]) => local(cells));
    } catch {
      selected = [];
    }
    return {
      id: ID,
      name: workbook.name,
      active: active.name,
      selected,
      manual: application.calculationMode === 'Manual',
      ...(ownSign && { currency: ownSign }),
      names: names.items
        .filter(({ visible, type }) => visible && type === 'Range')
        .map(({ name, formula }) => ({ name, refers: String(formula) })),
      sheets: found.map(({ sheet, used, frozen, filter }, i): SheetInfo => {
        const { tables, pivots } = more[i];
        const held = frozen.isNullObject ? undefined : parseArea(local(frozen.address), '');
        return {
          name: sheet.name,
          ...(!used.isNullObject && { used: local(used.address) }),
          ...(sheet.visibility !== 'Visible' && { hidden: true }),
          ...(sheet.protection.protected && { locked: true }),
          tables: tables.map(({ table, range }) => ({
            ...{ name: table.name, range: local(range.address) },
            ...(table.showTotals && { totals: true }),
          })),
          charts: sheet.charts.items.map(({ name, title, chartType: type }) => ({
            ...{ name, title: title.text || undefined, type: chartType(type) },
          })),
          ...(pivots.length && { pivots: pivots.map(({ address }) => local(address)) }),
          ...(held && { frozen: frozenIn(held) }),
          ...(sheet.autoFilter.enabled &&
            !filter.isNullObject && {
              filter: { range: local(filter.address), hides: sheet.autoFilter.isDataFiltered },
            }),
        };
      }),
    };
  });
}
/** The rows and columns that stay in sight, by the cells that do. */
const frozenIn = ({ bottom, right }: Area) => ({
  rows: bottom === MOST_ROWS ? 0 : bottom,
  columns: right === MOST_COLUMNS ? 0 : right,
});

const LINES = {
  top: 'EdgeTop',
  bottom: 'EdgeBottom',
  left: 'EdgeLeft',
  right: 'EdgeRight',
  rows: 'InsideHorizontal',
  columns: 'InsideVertical',
} as const;
const lineOf = ({ style, weight, color }: Excel.CellBorder = {}) =>
  !style || style === 'None'
    ? 'none'
    : `${style === 'Double' ? 'double' : (weight ?? 'Thin').toLowerCase()} ${(color || '#000000').toUpperCase()}`;

/** How the cells of a part look, in what is asked for. */
function lookOf(cell: Excel.CellProperties, number: string | undefined, keys: LookKey[]): Look {
  const { font, fill, borders, horizontalAlignment, wrapText } = cell.format ?? {};
  const all: Record<LookKey, () => Look[LookKey]> = {
    number: () => number,
    bold: () => Boolean(font?.bold),
    italic: () => Boolean(font?.italic),
    underline: () => Boolean(font?.underline && font.underline !== 'None'),
    color: () => (font?.color || '#000000').toUpperCase(),
    size: () => font?.size ?? 11,
    font: () => font?.name ?? '',
    fill: () =>
      !fill?.pattern || fill.pattern === 'None' ? 'none' : (fill.color || '#FFFFFF').toUpperCase(),
    align: () => {
      const align = (horizontalAlignment ?? 'General').toLowerCase();
      return ['left', 'center', 'right'].includes(align) ? (align as Look['align']) : 'general';
    },
    wrap: () => Boolean(wrapText),
    lines: () => ({
      top: lineOf(borders?.top),
      bottom: lineOf(borders?.bottom),
      left: lineOf(borders?.left),
      right: lineOf(borders?.right),
    }),
  };
  return Object.fromEntries(keys.map((key) => [key, all[key]()]));
}
const LINE = { color: true, style: true, weight: true };
function askedFor(keys: LookKey[]): Excel.CellPropertiesLoadOptions {
  const any = (...some: LookKey[]) => some.some((key) => keys.includes(key));
  return {
    format: {
      ...(any('bold', 'italic', 'underline', 'color', 'size', 'font') && {
        font: { bold: true, italic: true, underline: true, color: true, size: true, name: true },
      }),
      ...(any('fill') && { fill: { color: true, pattern: true } }),
      ...(any('align') && { horizontalAlignment: true }),
      ...(any('wrap') && { wrapText: true }),
      ...(any('lines') && { borders: { top: LINE, bottom: LINE, left: LINE, right: LINE } }),
    },
  } as Excel.CellPropertiesLoadOptions;
}

/** Carries out one step. Reading is for the caller to sync, so that several can go together. */
type Doing = (context: Excel.RequestContext) => Promise<Reply>;

function doing(step: Step): Doing {
  if (step.do === 'addSheet')
    return async (context) => {
      const { worksheets } = context.workbook;
      const after = step.after ? worksheets.getItem(step.after) : undefined;
      after?.load('position');
      await context.sync();
      const sheet = worksheets.add(step.name);
      if (after) sheet.position = after.position + 1;
      await context.sync();
      return { name: step.name };
    };
  if (step.do === 'removeSheet' || step.do === 'renameSheet')
    return async (context) => {
      const sheet = context.workbook.worksheets.getItem(step.name);
      if (step.do === 'removeSheet') sheet.delete();
      else sheet.name = step.to;
      await context.sync();
      return {};
    };
  const sheetIn = (context: Excel.RequestContext) =>
    context.workbook.worksheets.getItem(step.sheet);
  const area = 'range' in step && step.range ? parseArea(step.range, step.sheet)! : { ...NO_CELLS };
  const rangeIn = (context: Excel.RequestContext) =>
    sheetIn(context).getRange(addressOf(area, false));
  /** Something that says nothing of what was there. */
  const plainly =
    (act: (range: Excel.Range, sheet: Excel.Worksheet) => void): Doing =>
    async (context) => {
      act(rangeIn(context), sheetIn(context));
      await context.sync();
      return {};
    };
  switch (step.do) {
    case 'cells':
      return async (context) => {
        const sheet = sheetIn(context);
        const values: Cell[][] = [];
        const formulas: [number, number, string][] = [];
        const codes: string[][] = [];
        for (const part of partsOf(area)) {
          const range = sheet.getRange(addressOf(part, false));
          range.load('values,formulas,numberFormat');
          await context.sync();
          const written = range.formulas as Cell[][];
          (range.values as Cell[][]).forEach((row, r) => {
            const at = part.top - area.top + r;
            // A text that begins with = is no formula: it is its own value.
            written[r].forEach((entry, c) => {
              if (typeof entry === 'string' && entry.startsWith('=') && entry !== row[c])
                formulas.push([at, c, entry]);
            });
            values.push(row.map((value) => (value === '' ? null : value)));
          });
          for (const row of range.numberFormat as string[][])
            codes.push(row.map((code) => withOwnSign(code, ownSign)));
        }
        return { values, formulas, formats: formatsOf(area, codes) };
      };
    case 'looks':
      return async (context) => {
        const sheet = sheetIn(context);
        const looks: Look[][] = [];
        for (const part of partsOf(area)) {
          const range = sheet.getRange(addressOf(part, false));
          if (step.keys.includes('number')) range.load('numberFormat');
          const found = range.getCellProperties(askedFor(step.keys));
          await context.sync();
          found.value.forEach((row, r) =>
            looks.push(
              row.map((cell, c) =>
                lookOf(
                  cell,
                  step.keys.includes('number')
                    ? withOwnSign(range.numberFormat[r][c], ownSign)
                    : undefined,
                  step.keys,
                ),
              ),
            ),
          );
        }
        const same = (one: Look, other: Look) => JSON.stringify(one) === JSON.stringify(other);
        return {
          blocks: blocksOf(rowsOf(area), columnsOf(area), (r, c) => looks[r][c], same).map(
            ({ value, ...block }) => ({ range: within(area, block), look: value }),
          ),
        };
      };
    case 'write':
      return async (context) => {
        const sheet = sheetIn(context);
        for (const part of partsOf(area)) {
          const rows = step.cells.slice(part.top - area.top, part.bottom - area.top + 1);
          // Nothing (null) leaves a cell as it is.
          sheet.getRange(addressOf(part, false)).formulas = rows as Cell[][];
          await context.sync();
        }
        return {};
      };
    case 'style':
      return plainly((range) => styled(range, step.look, area));
    case 'likewise':
      return plainly((range, sheet) =>
        range.copyFrom(sheet.getRange(step.from), Excel.RangeCopyType.formats),
      );
    case 'width':
      return async (context) => {
        const range = rangeIn(context);
        const columns = Array.from({ length: columnsOf(area) }, (_, i) => range.getColumn(i));
        columns.forEach(({ format }) => format.load('columnWidth'));
        await context.sync();
        const before = columns.map(({ format }) => format.columnWidth);
        if (step.to === 'fit') {
          range.format.autofitColumns();
          columns.forEach(({ format }) => format.load('columnWidth'));
          await context.sync();
          columns.forEach(({ format }, i) => {
            const now = Math.min(format.columnWidth, WIDEST);
            format.columnWidth = Math.max(now, before[i]);
          });
        } else {
          const { to } = step;
          columns.forEach(({ format }, i) => (format.columnWidth = toPoints(to[i])));
        }
        await context.sync();
        return { widths: before.map(toCharacters) };
      };
    case 'insert':
      return plainly((range) => range.insert(step.move === 'down' ? 'Down' : 'Right'));
    case 'delete':
      return plainly((range) => range.delete(step.move === 'up' ? 'Up' : 'Left'));
    case 'sort':
      return plainly((range) =>
        range.sort.apply(
          step.by.map(({ column, down }) => ({ key: column, ascending: !down })),
          false,
          false,
        ),
      );
    case 'addTable':
      return async (context) => {
        const { tables } = sheetIn(context);
        const table = tables.add(addressOf(area, false), true);
        table.load('id');
        await context.sync();
        await finished(
          context,
          () => {
            if (step.name) table.name = step.name;
            table.style = step.style ?? 'TableStyleMedium2';
            table.load('name');
          },
          () => tables.getItem(table.id).convertToRange(),
        );
        return { name: table.name };
      };
    case 'removeTable':
      return plainly((_, sheet) => sheet.tables.getItem(step.name).convertToRange());
    case 'resizeTable':
      if (!has('1.13')) throw new Error(tooOld());
      return plainly((_, sheet) => sheet.tables.getItem(step.name).resize(step.range));
    case 'totals':
      return plainly((_, sheet) => {
        sheet.tables.getItem(step.name).showTotals = step.on;
      });
    case 'addChart':
      return async (context) => ({ name: await addChart(context, sheetIn(context), step.chart) });
    case 'removeChart':
      return plainly((_, sheet) => sheet.charts.getItem(step.name).delete());
    case 'changeChart':
      return async (context) => {
        const chart = sheetIn(context).charts.getItem(step.name);
        chart.load('chartType,title/text');
        await context.sync();
        const before = { type: chartType(chart.chartType), title: chart.title.text ?? '' };
        if (step.type) chart.chartType = CHARTS[step.type];
        if (step.title !== undefined) chart.title.text = step.title;
        await context.sync();
        return { chart: before };
      };
    case 'addRule':
      return async (context) => {
        const formats = rangeIn(context).conditionalFormats;
        const added = formats.add(RULES[step.rule.when.is]);
        added.load('id');
        await context.sync();
        await finished(
          context,
          () => setRule(added, step.rule, area),
          () => formats.getItem(added.id).delete(),
        );
        return { name: added.id };
      };
    case 'removeRule':
      return plainly((range) => range.conditionalFormats.getItem(step.id).delete());
    case 'options':
      return async (context) => {
        const { dataValidation } = rangeIn(context);
        dataValidation.load('type,rule');
        await context.sync();
        const { type, rule } = dataValidation;
        const source = type === 'List' ? rule?.list?.source : undefined;
        // Choices from other cells, and other checks, couldn't be had back.
        const own = typeof source === 'string' && !source.startsWith('=');
        if (type !== 'None' && !own)
          throw new Error(
            t(
              '这些单元格已有其他的数据验证，没有改动。',
              'These cells have another kind of data validation, so they weren’t changed.',
            ),
          );
        if (step.list) {
          dataValidation.clear();
          dataValidation.rule = { list: { inCellDropDown: true, source: step.list.join(',') } };
        } else dataValidation.clear();
        await context.sync();
        return { list: own ? (source as string).split(',') : null };
      };
    case 'freeze':
      return async (context) => {
        const { freezePanes } = sheetIn(context);
        const held = freezePanes.getLocationOrNullObject();
        held.load('address');
        await context.sync();
        const before = held.isNullObject
          ? { rows: 0, columns: 0 }
          : frozenIn(parseArea(local(held.address), '')!);
        freezePanes.unfreeze();
        const { rows, columns } = step;
        if (rows && columns)
          freezePanes.freezeAt(
            sheetIn(context).getRange(
              addressOf({ sheet: '', top: 1, left: 1, bottom: rows, right: columns }, false),
            ),
          );
        else if (rows) freezePanes.freezeRows(rows);
        else if (columns) freezePanes.freezeColumns(columns);
        await context.sync();
        return { frozen: before };
      };
    case 'filter':
      return async (context) => {
        const { autoFilter } = sheetIn(context);
        const held = autoFilter.getRangeOrNullObject();
        held.load('address');
        await context.sync();
        const before = held.isNullObject ? null : local(held.address);
        if (before) autoFilter.remove();
        if (step.range) {
          const range = rangeIn(context);
          autoFilter.apply(range);
          for (const { column, values, meets = [] } of step.by ?? [])
            autoFilter.apply(
              range,
              column,
              values
                ? { filterOn: 'Values', values }
                : {
                    ...{ filterOn: 'Custom', criterion1: meets[0] },
                    ...(meets[1] && { criterion2: meets[1], operator: 'And' }),
                  },
            );
        }
        await context.sync();
        return { range: before };
      };
    case 'select':
      return plainly((range, sheet) => {
        sheet.activate();
        range.select();
      });
  }
}
const NO_CELLS: Area = { sheet: '', top: 1, left: 1, bottom: 1, right: 1 };
/** No column gets wider than this by itself, in points: long texts would push all else away. */
const WIDEST = 330;

const within = (area: Area, block: Omit<Area, 'sheet'>) =>
  addressOf(
    {
      sheet: area.sheet,
      top: area.top + block.top,
      left: area.left + block.left,
      bottom: area.top + block.bottom,
      right: area.left + block.right,
    },
    false,
  );
const formatsOf = (area: Area, codes: string[][]) =>
  blocksOf(rowsOf(area), columnsOf(area), (r, c) => codes[r][c]).map(({ value, ...block }) => ({
    ...{ range: within(area, block), code: value },
  }));

function styled(range: Excel.Range, look: Look, area: Area) {
  const { format } = range;
  if (look.number !== undefined) {
    const { number } = look;
    // One value stands for all cells; a table of them would be long for whole columns.
    range.numberFormat =
      sizeOf(area) > AT_ONCE
        ? (number as unknown as string[][])
        : Array.from({ length: rowsOf(area) }, () =>
            Array.from({ length: columnsOf(area) }, () => number),
          );
  }
  if (look.bold !== undefined) format.font.bold = look.bold;
  if (look.italic !== undefined) format.font.italic = look.italic;
  if (look.underline !== undefined) format.font.underline = look.underline ? 'Single' : 'None';
  if (look.color !== undefined) format.font.color = look.color;
  if (look.size !== undefined) format.font.size = look.size;
  if (look.font) format.font.name = look.font;
  if (look.fill === 'none') format.fill.clear();
  else if (look.fill !== undefined) format.fill.color = look.fill;
  if (look.align !== undefined)
    format.horizontalAlignment = (look.align.charAt(0).toUpperCase() +
      look.align.slice(1)) as 'Left';
  if (look.wrap !== undefined) format.wrapText = look.wrap;
  for (const [edge, line] of Object.entries(look.lines ?? {})) {
    // There is nothing between the rows of a single one.
    if ((edge === 'rows' && rowsOf(area) < 2) || (edge === 'columns' && columnsOf(area) < 2))
      continue;
    const border = format.borders.getItem(LINES[edge as keyof typeof LINES]);
    const [weight, color] = line.split(' ');
    if (weight === 'none') border.style = 'None';
    else {
      border.style = weight === 'double' ? 'Double' : 'Continuous';
      if (weight !== 'double')
        border.weight = (weight.charAt(0).toUpperCase() + weight.slice(1)) as 'Thin';
      border.color = color;
    }
  }
}

/** Finishes something that was added, or takes it away again. */
async function finished(context: Excel.RequestContext, finish: () => void, drop: () => void) {
  try {
    finish();
    await context.sync();
  } catch (error) {
    try {
      drop();
      await context.sync();
    } catch {
      // It says why it failed first.
    }
    throw error;
  }
}

/** Makes a chart of some ranges, wherever they stand. */
async function addChart(
  context: Excel.RequestContext,
  sheet: Excel.Worksheet,
  { type, title, labels, series, at, width, height }: ChartSpec,
): Promise<string> {
  const { worksheets } = context.workbook;
  const rangeOf = (address: string) => {
    const area = parseArea(address, '')!;
    return worksheets.getItem(area.sheet).getRange(addressOf(area, false));
  };
  const names = series.map(({ nameAt }) => {
    const cell = nameAt ? rangeOf(nameAt) : undefined;
    cell?.load('text');
    return cell;
  });
  await context.sync();
  const chart = sheet.charts.add(CHARTS[type], rangeOf(series[0].values), 'Auto');
  chart.load('name');
  chart.series.load('items/name');
  await context.sync();
  await finished(
    context,
    () => {
      // What Excel made of the first range by itself is put in anew, with names and labels.
      chart.series.items.forEach((one) => one.delete());
      series.forEach(({ name, values }, i) => {
        const own = chart.series.add(names[i]?.text[0][0] || name || '');
        own.setValues(rangeOf(values));
        if (labels) own.setXAxisValues(rangeOf(labels));
      });
      chart.title.text = title;
      chart.legend.visible = series.length > 1 || type === 'pie' || type === 'doughnut';
      chart.legend.position = 'Bottom';
      chart.setPosition(at);
      chart.width = width;
      chart.height = height;
    },
    () => sheet.charts.getItem(chart.name).delete(),
  );
  return chart.name;
}

type RuleKind = 'CellValue' | 'ContainsText' | 'PresetCriteria' | 'TopBottom' | 'Custom';
const RULES: Record<Rule['when']['is'], RuleKind> = {
  below: 'CellValue',
  above: 'CellValue',
  equal: 'CellValue',
  'at least': 'CellValue',
  'at most': 'CellValue',
  between: 'CellValue',
  containing: 'ContainsText',
  duplicate: 'PresetCriteria',
  empty: 'PresetCriteria',
  error: 'PresetCriteria',
  largest: 'TopBottom',
  smallest: 'TopBottom',
  formula: 'Custom',
};
/** Says when a rule colors cells, and how. */
function setRule(
  own: Excel.ConditionalFormat,
  { when, color, fill, bold }: Rule,
  { top, left }: Area,
) {
  const text = (value: number | string) =>
    typeof value === 'number' ? String(value) : `="${value.replace(/"/g, '""')}"`;
  const OPERATORS = {
    below: 'LessThan',
    above: 'GreaterThan',
    equal: 'EqualTo',
    'at least': 'GreaterThanOrEqual',
    'at most': 'LessThanOrEqual',
  } as const;
  const painted = (format: Excel.ConditionalRangeFormat) => {
    if (color) format.font.color = color;
    if (bold) format.font.bold = true;
    if (fill) format.fill.color = fill;
  };
  switch (when.is) {
    case 'below':
    case 'above':
    case 'equal':
    case 'at least':
    case 'at most':
    case 'between':
      painted(own.cellValue.format);
      own.cellValue.rule =
        when.is === 'between'
          ? { formula1: String(when.from), formula2: String(when.to), operator: 'Between' }
          : { formula1: text(when.value), operator: OPERATORS[when.is] };
      return;
    case 'containing':
      painted(own.textComparison.format);
      own.textComparison.rule = { operator: 'Contains', text: when.text };
      return;
    case 'duplicate':
    case 'empty':
    case 'error': {
      painted(own.preset.format);
      const criterion = { duplicate: 'DuplicateValues', empty: 'Blanks', error: 'Errors' } as const;
      own.preset.rule = { criterion: criterion[when.is] };
      return;
    }
    case 'largest':
    case 'smallest':
      painted(own.topBottom.format);
      own.topBottom.rule = {
        rank: when.count,
        type: when.is === 'largest' ? 'TopItems' : 'BottomItems',
      };
      return;
    case 'formula':
      painted(own.custom.format);
      // In the other style its cells would be counted from the one with the cursor.
      own.custom.rule.formulaR1C1 = inR1C1(when.formula, top, left);
  }
}

const tooOld = () =>
  t(
    '这个版本的 Excel 做不到，请更新 Office。',
    'This version of Excel can’t do that. Update Office.',
  );
/** What Excel says when it refuses something, in its own words where there are any. */
function refusal(error: unknown): string {
  const { message = '', code = '' } = (error ?? {}) as { message?: string; code?: string };
  if (code === 'InvalidOperationInCellEditMode' || /cell.?edit/i.test(`${code} ${message}`))
    return t(
      '有单元格正在编辑，请先按回车或 Esc，再试一次。',
      'A cell is being edited. Press Enter or Esc first, then try again.',
    );
  if (code === 'AccessDenied' || /protect/i.test(message))
    return t(
      '工作表受保护，Excel 没有允许这项改动。',
      'The sheet is protected, so Excel didn’t allow this change.',
    );
  return message.trim() || t('Excel 没有完成这项操作。', 'Excel didn’t carry this out.');
}

/** The workbook of this pane, or nothing where Excel is too old for it. */
export function createWorkbookAccess(): WorkbookAccess | undefined {
  if (!has(NEEDED_API)) return undefined;
  return {
    overview,
    async run(steps) {
      const replies: Reply[] = [];
      try {
        await Excel.run({ delayForCellEdit: true }, async (context) => {
          for (const step of steps) replies.push(await doing(step)(context));
        });
        return { replies };
      } catch (error) {
        return { replies, failed: refusal(error) };
      }
    },
  };
}
