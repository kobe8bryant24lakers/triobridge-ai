import type { Grid } from '../../workbook/grid';
import { dateIn, isDateFormat, isoOf, numberIn, partsOf, shownAs } from '../../workbook/numbers';
import type { BlockInfo } from '../../workbook/profile';
import { columnNamed, plainWhere, readCondition, rowsWhere } from '../../workbook/query';
import {
  addressOf,
  cellAt,
  columnName,
  columnsOf,
  overlaps,
  sheetPrefix,
  referencesIn,
  rowsOf,
  rowWise,
  type Area,
} from '../../workbook/refs';
import type { Cell, Filtered, Look, Rule, Step } from '../../workbook/types';
import {
  areaIn,
  blockIn,
  fieldsOf,
  needless,
  noneLike,
  refuse,
  stepOn,
  writable,
  type Desk,
  type Fields,
  type Made,
} from './changes';
import { formulaFor, formulaIn, plainSigns, withNames } from './formula';
import { formatOf } from './ops-cells';
import { sheetNamed } from './read';

const COLORS: Record<string, string> = {
  ...{ red: '#C00000', orange: '#ED7D31', yellow: '#FFC000', green: '#00803C', blue: '#2447A8' },
  ...{ purple: '#7030A0', black: '#000000', white: '#FFFFFF', grey: '#7F7F7F', pink: '#D63384' },
  ...{ teal: '#008080', brown: '#833C0B', gold: '#BF9000', navy: '#1F2A44', cyan: '#00A3C4' },
  // Light ones for cells with dark letters, and dark ones the other way round.
  ...{ 'light red': '#FBE3E3', 'light orange': '#FCE4D6', 'light yellow': '#FFF2CC' },
  ...{ 'light green': '#E2EFDA', 'light blue': '#E9EEF8', 'light purple': '#EFE6F7' },
  ...{ 'light grey': '#F2F2F2', 'light pink': '#FBE4F0', 'light teal': '#DDF1F1' },
  ...{ 'dark red': '#8B0000', 'dark green': '#00572A', 'dark blue': '#1F2A44' },
  ...{ 'dark grey': '#404040', 'dark orange': '#C55A11', 'dark purple': '#4B1F6F' },
};
/** What Chinese calls them, with a 浅 or 深 before it or a 色 after it. */
const HUES: Record<string, string> = {
  ...{ 红: 'red', 橙: 'orange', 黄: 'yellow', 绿: 'green', 蓝: 'blue', 紫: 'purple', 黑: 'black' },
  ...{ 白: 'white', 灰: 'grey', 粉: 'pink', 粉红: 'pink', 棕: 'brown', 青: 'teal', 金: 'gold' },
};
function colorNamed(text: string): string | undefined {
  const [, light, dark, hue] = /^(?:([浅淡])|([深暗]))?(.{1,2}?)色?$/.exec(text) ?? [];
  if (hue && HUES[hue]) return COLORS[`${light ? 'light ' : dark ? 'dark ' : ''}${HUES[hue]}`];
  const parts = text
    .toLowerCase()
    .replace(/[\s_-]+/g, '')
    .replace('gray', 'grey');
  const [, tone, own] = /^(light|pale|soft|dark|deep)?(.+)$/.exec(parts) ?? [];
  return COLORS[`${!tone ? '' : /^[dD]/.test(tone) ? 'dark ' : 'light '}${own}`];
}
function colorIn(given: unknown, name: string): string | undefined {
  if (given === undefined || given === null) return undefined;
  const text = String(given).trim();
  const parts = /^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/i.exec(text)?.slice(1);
  if (parts?.every((one) => Number(one) < 256))
    return `#${parts.map((one) => Number(one).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
  if (/^#?[0-9a-f]{6}$/i.test(text)) return `#${text.replace('#', '').toUpperCase()}`;
  if (/^#[0-9a-f]{3}$/i.test(text))
    return `#${[...text.slice(1)]
      .map((one) => one + one)
      .join('')
      .toUpperCase()}`;
  return colorNamed(text) ?? refuse(`${name} has to be a color like #2447A8, and not “${text}”`);
}
const yes = (given: unknown): boolean | undefined =>
  typeof given === 'boolean' ? given : undefined;

/** Reads how cells are to look. */
function lookIn(desk: Desk, op: Fields): Look {
  const look: Look = {};
  const put = <K extends keyof Look>(key: K, value: Look[K] | undefined) => {
    if (value !== undefined) look[key] = value;
  };
  const number = formatOf(desk, op.number ?? op.numberFormat);
  // “#,##0.00” with a “¥” beside it.
  const sign = /^\s*[¥￥$€£₩₹]\s*$/.test(String(op.currency ?? ''))
    ? String(op.currency).trim()
    : '';
  put('number', number && sign && /^[#0]/.test(number) ? sign + number : number);
  put('bold', yes(op.bold));
  put('italic', yes(op.italic));
  put('underline', yes(op.underline));
  put('wrap', yes(op.wrap));
  put('color', colorIn(op.color, 'color'));
  put(
    'fill',
    op.fill === null || /^(?:none|no|transparent)$/i.test(String(op.fill))
      ? 'none'
      : colorIn(op.fill, 'fill'),
  );
  const size = desk.read.info.wholeSizes ? Math.round(Number(op.size)) : Number(op.size);
  if (op.size !== undefined)
    put('size', size >= 4 && size <= 96 ? size : refuse('size has to be from 4 to 96'));
  if (typeof op.font === 'string' && op.font.trim()) put('font', op.font.trim().slice(0, 60));
  if (op.align !== undefined) {
    const align = String(op.align).toLowerCase();
    put(
      'align',
      ['left', 'center', 'right', 'general'].includes(align)
        ? (align as Look['align'])
        : refuse('align can be left, center, right or general'),
    );
  }
  if (op.border !== undefined || op.borders !== undefined) {
    const given = op.border ?? op.borders;
    const own = typeof given === 'object' ? fieldsOf(given) : { which: given };
    const which =
      own.which === true
        ? 'all'
        : own.which === false || own.which === null
          ? 'none'
          : String(own.which ?? own.edges ?? 'all').toLowerCase();
    const line = `${String(own.style ?? op.borderStyle ?? 'thin').toLowerCase()} ${colorIn(own.color ?? op.borderColor, 'the border’s color') ?? '#BFBFBF'}`;
    if (!/^(?:thin|medium|thick|double) /.test(line))
      refuse('a border can be thin, medium, thick or double');
    const EDGES: Record<string, (keyof NonNullable<Look['lines']>)[]> = {
      all: ['top', 'bottom', 'left', 'right', 'rows', 'columns'],
      ...{
        outline: ['top', 'bottom', 'left', 'right'],
        outside: ['top', 'bottom', 'left', 'right'],
      },
      ...{ inside: ['rows', 'columns'], rows: ['rows'], horizontal: ['top', 'bottom', 'rows'] },
      ...{ top: ['top'], bottom: ['bottom'], left: ['left'], right: ['right'] },
      none: ['top', 'bottom', 'left', 'right', 'rows', 'columns'],
    };
    const edges = EDGES[which] ?? refuse(`border can be ${Object.keys(EDGES).join(', ')}`);
    put('lines', Object.fromEntries(edges.map((edge) => [edge, which === 'none' ? 'none' : line])));
  }
  return look;
}

/**
 * Shares and dates that would be shown as plain numbers: 25% as 0.3, and a day as 46,027. That is
 * hardly ever what is meant.
 */
function checkNumbers({ read }: Desk, area: Area, code: string) {
  if (/@|general/i.test(code) || isDateFormat(code)) return;
  const grid = read.grids.get(area.sheet);
  if (!grid) return;
  const { columns = [], body } =
    read.blocks.get(area.sheet)?.find((one) => overlaps(one.body, area)) ?? {};
  const own = columns.find(({ column }) => column === area.left);
  const first = Math.max(area.top, body?.top ?? 1);
  if (
    own?.kind === 'date' &&
    area.right === area.left &&
    isDateFormat(grid.format(first, area.left))
  ) {
    const other = columns.find(({ kind }) => kind === 'number');
    refuse(
      `${addressOf(area)}${own.name ? ` (${own.name})` : ''} has dates, and ${code} would show ${isoOf(Number(grid.value(first, area.left)))} as a plain number. Call the column that is meant by its name${other?.name ? `, such as ${sheetPrefix(area.sheet)}${other.name}` : ''}`,
    );
  }
  if (code.includes('%')) return;
  let numbers = 0;
  for (let row = area.top; row <= Math.min(area.bottom, area.top + 200); row++)
    for (let column = area.left; column <= area.right; column++) {
      if (typeof grid.value(row, column) !== 'number') continue;
      if (!grid.format(row, column).includes('%')) return;
      numbers++;
    }
  const decimals = /\.(0+)/.exec(code)?.[1];
  if (numbers)
    refuse(
      `${addressOf(area)} shows percentages, and ${code} would show 25% as ${decimals ? (0.25).toFixed(decimals.length) : '0'}. Give "0${decimals ? `.${decimals}` : ''}%", or "general" when the plain numbers are wanted`,
    );
}

/** So many decimals, in the format that the first number of an area has: 0.0% for one of a share. */
function decimalsIn(desk: Desk, count: number, area: Area): string {
  if (!Number.isInteger(count) || count < 0 || count > 10)
    return refuse('number is a format, or how many decimals there are to be, from 0 to 10');
  const grid = desk.read.grids.get(area.sheet)!;
  const zeros = count ? `.${'0'.repeat(count)}` : '';
  for (let row = area.top; row <= Math.min(area.bottom, grid.area.bottom); row++)
    for (let column = area.left; column <= Math.min(area.right, grid.area.right); column++) {
      if (typeof grid.value(row, column) !== 'number') continue;
      const code = grid.format(row, column);
      if (code === 'General' || code === '@' || isDateFormat(code)) return `0${zeros}`;
      return code.replace(/0(?:\.[0#]+)?(?![0#,.])/g, `0${zeros}`);
    }
  return `0${zeros}`;
}
export function format(desk: Desk, op: Fields): Made {
  const given = [op.range ?? op.ranges ?? op.table].flat();
  const areas = given.map((range) => writable(desk, areaIn(desk, range)));
  const { number: count = op.decimals } = op;
  const look = lookIn(
    desk,
    typeof count === 'number' ? { ...op, number: decimalsIn(desk, count, areas[0]) } : op,
  );
  const { number } = look;
  if (number) areas.forEach((area) => checkNumbers(desk, area, number));
  const width =
    op.width === undefined || op.width === null
      ? undefined
      : /^(?:auto|fit)/i.test(String(op.width))
        ? ('fit' as const)
        : Number(op.width);
  if (typeof width === 'number' && !(width >= 1 && width <= 255))
    refuse('width can be "auto" or a number of characters');
  const from = op.like === undefined ? undefined : areaIn(desk, op.like, 'like');
  if (from && areas.some((area) => area.sheet !== from.sheet))
    refuse('like has to be on the same sheet');
  // The looks of a column’s name are none for the values under it.
  const isName =
    from &&
    (desk.read.blocks.get(from.sheet) ?? []).some(
      ({ header, body }) =>
        from.top === header &&
        from.bottom === header &&
        areas.every((area) => rowsOf(area) > 1 && area.top >= body.top && overlaps(area, body)),
    );
  if (isName && !Object.keys(look).length && width === undefined)
    refuse(`${addressOf(from)} is the name of the column. Take the looks of values instead`);
  const like = isName ? undefined : from;
  if (!Object.keys(look).length && width === undefined && !like)
    refuse(
      'it doesn’t say how the cells are to look: number, bold, color, fill, align, border, width and others',
    );
  const steps = areas.flatMap((area): Step[] => [
    ...(like ? likeSteps(area, like) : []),
    ...(Object.keys(look).length ? [{ do: 'style' as const, ...stepOn(area), look }] : []),
    ...(width === undefined
      ? []
      : [
          {
            do: 'width' as const,
            ...stepOn(area),
            to:
              width === 'fit'
                ? ('fit' as const)
                : Array.from({ length: columnsOf(area) }, () => width),
          },
        ]),
  ]);
  return {
    kind: 'format',
    areas,
    look,
    at: areas[0],
    ...(width !== undefined && { width }),
    ...(like && { like }),
    steps,
  };
}
/** The looks of one range for another: row by row or column by column where it is larger. */
function likeSteps(area: Area, like: Area): Step[] {
  const [rows, columns] = [rowsOf(like), columnsOf(like)];
  const steps: Step[] = [];
  for (let top = area.top; top <= area.bottom && steps.length < 500; top += rows)
    for (let left = area.left; left <= area.right && steps.length < 500; left += columns) {
      const own = {
        ...area,
        top,
        left,
        bottom: Math.min(area.bottom, top + rows - 1),
        right: Math.min(area.right, left + columns - 1),
      };
      const from = {
        ...like,
        bottom: like.top + rowsOf(own) - 1,
        right: like.left + columnsOf(own) - 1,
      };
      steps.push({ do: 'likewise', ...stepOn(own), from: addressOf(from, false) });
    }
  return steps;
}

/** A limit as a number: 1,000, 70% or 2026-03-01. */
function limitIn(words: string): number | undefined {
  const text = words.trim().replace(/^["“]|["”]$/g, '');
  const date = /^\d{4}\D\d/.test(text) ? dateIn(text) : undefined;
  return date && 'value' in date ? date.value : numberIn(text)?.value;
}
/** “E4 = "Paid"” or “State = Paid” as the formula it is, with the column by its name. */
function asFormula(text: string, block: BlockInfo | undefined): string {
  const [, left, sign, right] = /^([^=<>!]+?)\s*(<=|>=|<>|!=|==?|<|>)\s*(.+)$/.exec(text) ?? [];
  if (!left) return text;
  const isNamed = block?.columns.some(
    ({ name }) => name.trim().toLowerCase() === left.toLowerCase(),
  );
  if (!isNamed && !/^(?:\$?[A-Z]{1,3}\$?\d+|\[[^\]]+\])$/i.test(left)) return text;
  const limit = limitIn(right);
  const value =
    limit !== undefined ? limit : /^["“].*["”]$|[[(]/.test(right) ? right : `"${right}"`;
  const signs: Record<string, string> = { '!=': '<>', '==': '=' };
  return `=${isNamed ? `[${left}]` : left}${signs[sign] ?? sign}${String(value).replace(/[“”]/g, '"')}`;
}
/** Reads when a rule colors a cell: “< 0”, “between 1 and 5”, “contains late”, “top 10”. */
function whenIn(desk: Desk, given: unknown, area: Area): Rule['when'] {
  const within = desk.read.blocks.get(area.sheet)?.find((one) => overlaps(one.area, area));
  const text = asFormula(plainSigns(String(given ?? '').trim()), within);
  if (/^(?:negative|below zero|<\s*0|负数?)$/i.test(text)) return { is: 'below', value: 0 };
  if (/^(?:positive|above zero|正数?)$/i.test(text)) return { is: 'above', value: 0 };
  if (/^dup|repeat|重复/i.test(text)) return { is: 'duplicate' };
  if (/^(?:empty|blank|空)/i.test(text)) return { is: 'empty' };
  if (/^errors?$/i.test(text)) return { is: 'error' };
  // “= Paid” is a value. A formula has cells, names of columns, functions or signs in it.
  if (/^=/.test(text) && (referencesIn(text, area.sheet).length > 0 || /^=.*[[(<>]/.test(text))) {
    const own = formulaIn(desk, text, area.sheet);
    // The names of columns mean the same ones for every cell of a row.
    const formula = within ? withNames(desk, own, within, area.top, { fixed: true }) : own;
    return {
      is: 'formula',
      formula: rowWise(formulaFor(desk, formula, area, { ofRule: true }), area),
    };
  }
  const [, one, other] =
    /^(?:between\s*)?(\S+?)\s*(?:and|to|–|到|至)\s*(\S+)$/i.exec(text) ??
    /^(?:between\s*)?(-?[\d.,]+%?)\s*-\s*(-?[\d.,]+%?)$/i.exec(text) ??
    [];
  const [from, to] = [one, other].map((words) => (words ? limitIn(words) : undefined));
  if (from !== undefined && to !== undefined) return { is: 'between', from, to };
  const compared =
    /^(<=|>=|<|>|==?|below|above|less than|more than|greater than|at least|at most|equals?|is)\s*(.+)$/i.exec(
      text,
    );
  if (compared) {
    const [, sign, rest] = compared;
    const own = limitIn(rest) ?? rest.replace(/^["“]|["”]$/g, '');
    const SIGNS: Record<string, 'below' | 'above' | 'equal' | 'at least' | 'at most'> = {
      ...{
        '<': 'below',
        below: 'below',
        'less than': 'below',
        '>': 'above',
        above: 'above',
        'more than': 'above',
      },
      ...{
        'greater than': 'above',
        '>=': 'at least',
        'at least': 'at least',
        '<=': 'at most',
        'at most': 'at most',
      },
    };
    return { is: SIGNS[sign.toLowerCase()] ?? 'equal', value: own };
  }
  const ranked = /^(top|largest|highest|bottom|smallest|lowest)\s*(\d+)?/i.exec(text);
  if (ranked)
    return {
      is: /^(?:top|largest|highest)/i.test(ranked[1]) ? 'largest' : 'smallest',
      count: Number(ranked[2] ?? 10),
    };
  const words = /^(?:contain(?:s|ing)?|with|包含)\s*[:：]?\s*["“]?(.+?)["”]?$/i.exec(text)?.[1];
  if (words) return { is: 'containing', text: words };
  return refuse(
    'when can be "< 0", ">= 100", "between 1 and 5", "= Paid", "contains late", "duplicate", "empty", "error", "top 10", or a formula for the first cell',
  );
}
/** The cells of a range without the names of the columns, which are none of the values. */
function valuesIn(desk: Desk, op: Fields): Area {
  const area = areaIn(desk, op.range);
  const block = desk.read.blocks.get(area.sheet)?.find((one) => overlaps(one.area, area));
  const { body, header } = block ?? {};
  // The name of a column stands for its cells.
  const isName = area.top === header && area.bottom === header;
  const own = isName ? { ...area, top: body!.top, bottom: body!.bottom } : area;
  return writable(
    desk,
    body && own.top < body.top && own.bottom >= body.top ? { ...own, top: body.top } : own,
  );
}
/** Whether a value is one that a rule colors. Of others than limits and words nothing is told. */
function isLike(when: Rule['when'], value: Cell): boolean | undefined {
  const own = typeof value === 'number' ? value : undefined;
  const limit = 'value' in when && typeof when.value === 'number' ? when.value : undefined;
  switch (when.is) {
    case 'below':
      return limit === undefined ? undefined : own !== undefined && own < limit;
    case 'above':
      return limit === undefined ? undefined : own !== undefined && own > limit;
    case 'at least':
      return limit === undefined ? undefined : own !== undefined && own >= limit;
    case 'at most':
      return limit === undefined ? undefined : own !== undefined && own <= limit;
    case 'equal':
      return limit === undefined
        ? String(value ?? '').toLowerCase() === String(when.value).toLowerCase()
        : own === limit;
    case 'between':
      return own !== undefined && own >= when.from && own <= when.to;
    case 'containing':
      return String(value ?? '')
        .toLowerCase()
        .includes(when.text.toLowerCase());
    default:
      return undefined;
  }
}
/** Says so when a rule colors nothing now, and would in another column: that one may be meant. */
function nothingLike({ read }: Desk, area: Area, when: Rule['when']): string | undefined {
  const grid = read.grids.get(area.sheet);
  const block = read.blocks.get(area.sheet)?.find((one) => overlaps(one.body, area));
  if (!grid || !block) return undefined;
  const { body } = block;
  const other: string[] = [];
  for (let row = body.top; row <= body.bottom; row++)
    for (let column = body.left; column <= body.right; column++) {
      if (!isLike(when, grid.value(row, column))) continue;
      const cell = cellAt(area.sheet, row, column);
      if (overlaps(cell, area)) return undefined;
      other.push(addressOf(cell, false));
    }
  if (!other.length) return undefined;
  const some = other.slice(0, 5).join(', ');
  return `no cell of ${addressOf(area)} is like that now, and ${some}${other.length > 5 ? ' and others are' : other.length > 1 ? ' are' : ' is'}`;
}
/**
 * A limit that is a date, for several columns: the rows go by the one that has dates. Any amount
 * is less than a date, and would be colored as well.
 */
function byDate(desk: Desk, when: Rule['when'], given: unknown, own: Area): Rule['when'] {
  const limits: [sign: string, limit: unknown][] =
    when.is === 'between'
      ? [
          ['>=', when.from],
          ['<=', when.to],
        ]
      : 'value' in when
        ? [[COMPARES[when.is] ?? '=', when.value]]
        : [];
  const isDate = /\d{4}\s*[-/.年]\s*\d{1,2}/.test(String(given ?? ''));
  if (!isDate || own.left === own.right || !limits.length) return when;
  const block = desk.read.blocks.get(own.sheet)?.find((one) => overlaps(one.body, own));
  const dates = (block?.columns ?? []).filter(
    ({ column, kind }) => kind === 'date' && column >= own.left && column <= own.right,
  );
  const [date] = dates;
  if (dates.length !== 1)
    return refuse(
      dates.length
        ? `${addressOf(own)} has several columns with dates: ${dates.map(({ name }) => name).join(', ')}. For whole rows say which one: "when":"=[${date.name}]<DATE(2026,2,1)"`
        : `no column of ${addressOf(own)} has dates to hold against that`,
    );
  const cell = `$${columnName(date.column)}${own.top}`;
  const tests = limits.map(([sign, limit]) => {
    const { year, month, day } = partsOf(Number(limit));
    return `${cell}${sign}DATE(${year},${month},${day})`;
  });
  // An empty cell would be before any day.
  if (block && date.filled < rowsOf(block.body)) tests.unshift(`${cell}<>""`);
  return {
    is: 'formula',
    formula: tests.length > 1 ? `=AND(${tests.join(',')})` : `=${tests[0]}`,
  };
}
const COMPARES: Record<string, string> = {
  ...{ below: '<', above: '>', 'at least': '>=', 'at most': '<=' },
};
export function highlight(desk: Desk, op: Fields): Made {
  const own = valuesIn(desk, op);
  const when = byDate(desk, whenIn(desk, op.when, own), op.when, own);
  const color = colorIn(op.color, 'color');
  const fill = op.fill === undefined ? undefined : colorIn(op.fill, 'fill');
  const bold = yes(op.bold);
  const rule: Rule = {
    when,
    ...(color && { color }),
    ...(fill && { fill }),
    ...(bold && { bold }),
    ...(!color && !fill && !bold && { color: '#C00000' }),
  };
  const grid = desk.read.grids.get(own.sheet);
  const code = grid?.format(own.top, own.left) ?? '';
  const none = nothingLike(desk, own, when);
  return {
    kind: 'highlight',
    area: own,
    rule,
    at: own,
    ...(none && { none }),
    ...((code.includes('%') || isDateFormat(code)) && { code }),
    steps: [{ do: 'addRule', ...stepOn(own), rule }],
  };
}

export function options(desk: Desk, op: Fields): Made {
  const area = valuesIn(desk, op);
  const list = [
    ...new Set(
      [op.list ?? op.options ?? refuse('list is missing')]
        .flat()
        .map((one) => String(one).trim())
        .filter(Boolean),
    ),
  ];
  if (list.length < 1 || list.length > 50) refuse('list has to have 1 to 50 entries');
  if (list.some((one) => one.includes(','))) refuse('an entry of a dropdown can’t have a comma');
  if (list.join(',').length > 255)
    refuse('the entries of a dropdown can have 255 characters together');
  return {
    kind: 'options',
    area,
    list,
    at: area,
    steps: [{ do: 'options', ...stepOn(area), list }],
  };
}

export function table(desk: Desk, op: Fields): Made {
  const block = blockIn(desk, op.range ?? op.table);
  if (block.table) needless(`${addressOf(block.native!)} is a table already, “${block.table}”`);
  if (block.header === undefined)
    refuse(`${addressOf(block.area)} has no header row, which a table needs`);
  // Its own total row would become a row like the others.
  const area = writable(desk, { ...block.body, top: block.header! });
  const name =
    typeof op.name === 'string'
      ? op.name
          .trim()
          .replace(/[^\p{L}\p{N}_]/gu, '_')
          .replace(/^(?=\p{N})/u, '_')
          .slice(0, 60)
      : undefined;
  return {
    kind: 'table',
    ...{ area, at: area },
    ...(name && { name }),
    steps: [{ do: 'addTable', ...stepOn(area), ...(name && { name }) }],
  };
}

/** Conditions as a filter of Excel’s has them, column by column. */
function filtersOf(where: unknown, block: BlockInfo, grid: Grid): Filtered[] {
  const amount = (given: unknown) => {
    const date = typeof given === 'string' ? dateIn(given) : undefined;
    return String(date && 'value' in date ? date.value : given);
  };
  const found = new Map<number, Filtered>();
  for (const { column: name, ...tests } of plainWhere(where)) {
    const own = block.columns.find(({ column }) => column === columnNamed(block, name))!;
    const column = own.column - block.body.left;
    const before = found.get(column);
    const meets: string[] = [...(before?.meets ?? [])];
    let { values } = before ?? {};
    for (const [test, sign] of Object.entries({ above: '>', below: '<', from: '>=', to: '<=' }))
      if (tests[test] !== undefined) meets.push(`${sign}${amount(tests[test])}`);
    if (typeof tests.contains === 'string') meets.push(`=*${tests.contains}*`);
    if (tests.not !== undefined && !Array.isArray(tests.not)) meets.push(`<>${amount(tests.not)}`);
    if (tests.blank === false) meets.push('<>');
    if (tests.blank === true) values = [''];
    if (tests.is !== undefined && own.kind === 'date' && !Array.isArray(tests.is))
      meets.push(`>=${amount(tests.is)}`, `<${Number(amount(tests.is)) + 1}`);
    else if (tests.is !== undefined) {
      // All the spellings that there are of it.
      const [{ meets: like }] = readCondition({ column: name, is: tests.is }, block)!;
      const texts = new Set<string>();
      for (let row = block.body.top; row <= block.body.bottom; row++) {
        const value = grid.value(row, own.column);
        if (value === null || !like(value)) continue;
        const shown =
          typeof value === 'number' ? shownAs(value, grid.format(row, own.column)) : undefined;
        texts.add(shown ?? String(value));
      }
      values = [...texts];
    }
    if (meets.length > 2 || (meets.length && values))
      refuse('a filter can have two conditions a column, or values');
    found.set(column, { column, ...(values && { values }), ...(meets.length > 0 && { meets }) });
  }
  return [...found.values()];
}

export function view(desk: Desk, op: Fields): Made {
  const { read } = desk;
  const sheet =
    sheetNamed(read.info, String(op.sheet ?? read.info.active)) ??
    refuse(`there is no sheet “${String(op.sheet)}”`);
  const { name } = sheet;
  let frozen: { rows: number; columns: number } | undefined;
  if (op.freeze !== undefined) {
    const own = fieldsOf(op.freeze);
    const main = (read.blocks.get(name) ?? [])[0];
    const count = (given: unknown) => Math.max(0, Math.min(100, Math.round(Number(given)) || 0));
    frozen =
      op.freeze === false || op.freeze === null
        ? { rows: 0, columns: 0 }
        : op.freeze === true || typeof op.freeze === 'string'
          ? { rows: main?.header ?? 1, columns: 0 }
          : { rows: count(own.rows), columns: count(own.columns) };
  }
  let filter: Area | null | undefined;
  let by: Filtered[] = [];
  let rows: number | undefined;
  const where = op.where ?? (typeof op.filter === 'object' && op.filter ? op.filter : undefined);
  if (!where && (op.filter === false || op.filter === null)) {
    const { filter: there } = read.info.sheets.find((sheet) => sheet.name === name)!;
    if (!there && !frozen) needless(`there is no filter on “${name}”`);
    filter = there ? null : undefined;
  } else if (where || op.filter !== undefined) {
    const table = typeof op.filter === 'string' ? op.filter : (op.table ?? op.range ?? name);
    const block = blockIn(desk, table);
    filter = { ...block.body, top: block.header ?? block.body.top };
    if (where) {
      const grid = read.grids.get(block.area.sheet)!;
      rows = rowsWhere(grid, block, readCondition(where, block)).length;
      if (!rows) noneLike(desk, block, where);
      by = filtersOf(where, block, grid);
    }
  }
  if (!frozen && filter === undefined) refuse('it needs freeze or filter');
  const now = sheet.frozen ?? { rows: 0, columns: 0 };
  if (frozen && frozen.rows === now.rows && frozen.columns === now.columns) {
    if (filter === undefined) needless(`“${name}” is frozen like that already`);
    frozen = undefined;
  }
  return {
    kind: 'view',
    sheet: name,
    ...(frozen && { frozen }),
    ...(filter !== undefined && { filter }),
    ...(rows !== undefined && { rows, where: JSON.stringify(where) }),
    steps: [
      ...(frozen ? [{ do: 'freeze' as const, sheet: name, ...frozen }] : []),
      ...(filter !== undefined
        ? [
            {
              ...{ do: 'filter' as const, sheet: filter?.sheet ?? name },
              range: filter && addressOf(filter, false),
              ...(by.length > 0 && { by }),
            },
          ]
        : []),
    ],
  };
}
