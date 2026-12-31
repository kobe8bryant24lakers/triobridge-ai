import { asksOfBook } from '../../core/intent';
import type { MaterialContext } from '../../presentation/types';
import {
  addressOf,
  columnName,
  contains,
  isColumns,
  MOST_COLUMNS,
  overlaps,
  parseArea,
  referencesIn,
  sheetPrefix,
  sizeOf,
  type Area,
} from '../../workbook/refs';
import type { GivenAnswer } from '../shared/answer';
import type { PastTurn } from '../shared/conversation';
import { partsOf } from '../shared/figures';
import { DONE, YES } from '../shared/words';
import {
  fieldsOf,
  touched,
  type BookChange,
  type CellChange,
  type Fields,
  type Resolved,
} from './changes';
import { columnNamed, plainWhere } from '../../workbook/query';
import { misstated, numbersIn, unfounded, unheardNumbers } from './figures';
import { bookListing } from './map';
import { noted } from './noted';
import { selectedAreas, type BookRead } from './read';

// What a request wants, by its words, and how the changes of an answer stand to that.

/** Words that ask for something to go, or that say it is too much. */
const GONE =
  /删|去掉|去除|移除|拿掉|撤掉|不要|不需要|清除|剔除|多余|只留|只保留|\b(?:delete|remove|drop|discard|get rid|leave out|cut|without|redundant|unnecessary|keep only|only keep)\b|\btake\b.{0,30}\b(?:out|away|off)\b/i;
/** The same said only of what is there twice, or of nothing: repeated and empty rows, spaces. */
const OF_CLUTTER =
  /(?:删除?掉?|去掉?|去除|清除|移除|剔除|不要|\b(?:remove|delete|drop|get rid of|take out|strip|cut)\b)(?:\s|所有的?|全部的?|多余的?|the|all|any|and|extra|stray)*(?:重复|空行|空白|空格|空列|duplicat|repeated|double|empty|blank|(?:white)?spaces?\b)[^，。,.;；]*/gi;
/** The same said of looks, pictures and formulas: no row has to go for that. */
const OF_LOOKS =
  /(?:不要|不需要|不用|别用|去掉|去除|删除?掉?|移除|取消|清除|\b(?:remove|delete|drop|without|no|get rid of|take (?:out|away|off)|clear|don['’]t (?:want|need|use))\b)(?:\s|那个|这个|这些|所有的?|全部的?|任何|\b(?:the|all|any|those|these|that|this|an?)\b)*(?:条件格式|格式|颜色|底色|背景色?|高亮|图表?|[柱条线饼环形]+图|公式|函数|边框|加粗|粗体|小数|千分位|货币符号|百分号|筛选|冻结|(?:conditional )?format\w*|colou?rs?|colou?ring|highlight\w*|shading|fills?|charts?|graphs?|formulas?|borders?|bold|decimals?|filters?)[^，。,.;；]*?(?=[，。,.;；]|和|并|\band\b|$)/gi;
/** Words that mean rows that come twice, and rows with nothing in them. */
export const REPEATED = /去重|重复|\b(?:duplicat\w*|dedup\w*|repeated)\b/i;
const EMPTY = /空行|空白行|\b(?:empty|blank) (?:rows?|lines?)\b/i;
const TIDY = /清理|整理|清洗|\b(?:clean|tidy)\b/i;
/** A picture of figures, and one that is to go or to stay as it is. */
export const CHART =
  /图表|[柱条线饼环形积点]图|画[^，。]{0,8}图|作图|\b(?:charts?|graphs?|plot)\b/i;
export const NO_CHART =
  /(?:删|去掉|移除|不要|不用|不需要|别)[^，。]{0,8}图|图[^，。]{0,6}(?:删|去掉|不要|不变)|\b(?:remove|delete|drop|take|without|no|don['’]t)\b[^,.;]{0,24}\b(?:chart|graph|plot)/i;
/** A new column that is asked for, and words that mean a row. */
const COLUMN =
  /(?:[加添补]|新增|增加|插入)[^，。,；;]{0,10}列|\b(?:add|insert|new|create|append)\b[^,.;]{0,40}\bcolumns?\b/i;
const ROW = /行|\b(?:rows?|lines?)\b/i;
/** Currencies as they are asked for, and their signs. */
export const CURRENCIES: [words: RegExp, sign: string][] = [
  [/人民币|[¥￥]|\b(?:yuan|rmb|yen)\b/i, '¥'],
  [/美元|\$|\bdollars?\b/i, '$'],
  [/欧元|€|\beuros?\b/i, '€'],
  [/英镑|£|\bpounds?\b/i, '£'],
];
/** Something that is to be on a new sheet, and that no new one is wanted. */
const NEW_SHEET =
  /新(?:的|建的?)?(?:一[个张])?(?:工作)?表(?![头格])|新建[^，。,.；;]{0,8}(?:工作)?表(?![头格])|(?:另|单独)[^，。,.；;]{0,6}(?:工作)?表(?![头格])|\b(?:new|separate|another) (?:work)?(?:sheet|tab)s?\b|\b(?:sheet|tab) of (?:its|their) own\b/i;
const NO_SHEET =
  /(?:不要|别|不用|无需|不需要|不想)[^，。,.；;]{0,6}(?:新|另|单独)|\b(?:no|not|without|don['’]t)\b[^,.;]{0,24}\b(?:new|separate|another) (?:work)?(?:sheet|tab)/i;
/** What is to say the same everywhere: spellings, spaces and short forms. */
const ALIKE =
  /统一|一致|规范|标准化|归一|清理|整理|清洗|写法|错别字|拼写|\b(?:consistent\w*|consistency|standardi[sz]\w*|unif(?:y|orm)\w*|normali[sz]\w*|harmoni[sz]\w*|clean\w*|tidy\w*|typos?|(?:mis)?spell\w*)\b/i;
/** Words for cells that aren't the selected ones, or not only those. */
const PLACES =
  /表头|标题|抬头|合计|总计|[首末]行|[首末]列|整[个张]?(?:工作)?[表行列簿]|全表|所有的?(?:行|列|数据|单元格|工作表|表)|第\s*[\d一二三四五六七八九十]+\s*[行列]|[A-Z]{1,2}\s*列|\b(?:headers?|headings?|totals?|whole|entire|tables?|sheets?|tabs?|workbook|rows?|columns?|every cell)\b|\ball (?:of )?(?:the )?(?:data|cells)\b|\b[A-Z]{1,3}\d+\b/i;
/** Changes of cells that are there. */
const OF_CELLS: BookChange['kind'][] = [
  'set',
  'compute',
  'format',
  'highlight',
  'options',
  'clean',
];
/** Whether words speak of a column, in the singular or the plural. */
function speaksOf(words: string, name: string): boolean {
  const own = name.trim().toLowerCase();
  if (own.length < 2) return false;
  if (!/^[\w .-]+$/.test(own)) return words.toLowerCase().includes(own);
  const plain = own.replace(/s$/, '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`(?:^|\\W)${plain}(?:s|es)?(?:\\W|$)`, 'i').test(words);
}
/** Whether words name a label, however short it is. */
function namesLabel(words: string, label: string): boolean {
  const own = label.trim();
  if (!/^[\w .-]+$/.test(own)) return words.toLowerCase().includes(own.toLowerCase());
  const plain = own.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // “A” is no label in “a table”.
  return new RegExp(`(?:^|\\W)${plain}(?:\\W|$)`, own.length > 1 ? 'i' : '').test(words);
}
/** Words that only add something, and words that change what is there. */
const ADDS = /(?:加|添|补(?!全|齐)|插入)(?!\s*\d)|\b(?:add|insert|append)\b(?!\s*\d)/i;
const ALTERS =
  /改|换|替|更新|修|填|译|转|统一|整理|清|覆盖|重|调整|乘|除|减|四舍五入|\b(?:update|change|replace|fill|translate|convert|fix|correct|clean|standardi[sz]e|overwrite|rewrite|edit|round|turn|adjust|swap|rename|make|set|put)\b/i;
/** What has numbers of its own, before anybody knows the real ones. */
const INVENTED =
  /预算|计划|规划|模板|样例|示例|例子|排期|进度|清单|待办|日程|排班|课程表|\b(?:budget|plan(?:ner)?|template|examples?|samples?|schedule|tracker|check.?list|to-?do|forecast|roadmap|timeline)\b/i;
/** A total that is to be there, and formulas that add something up. */
const TOTALS =
  /(?:加|添|补|算|写)[^，。,.；;]{0,12}(?:合计|总计|小计|总和)|\b(?:add|insert|put|append|write)\b[^.;]{0,30}\b(?:totals?|sums?)\b/i;
const ADDS_UP = /\b(?:SUM\w*|SUBTOTAL|AGGREGATE|COUNT\w*)\s*\(|\+/i;
/** Words that speak of cells with nothing in them. */
const GAPS = /空|缺|补|填|漏|\b(?:empty|blank|missing|fill\w*|gaps?|complete|incomplete)\b/i;
/** Words that want what formulas give instead of them. */
const AS_VALUES =
  /[转变换改][成为换]?(?:固定|静态)?(?:数值|值|常量)|只[留保][留存]?(?:数值|结果|值)|去掉公式|不要公式|(?:粘贴|贴)[^，。]{0,3}值|\b(?:plain|static|fixed|hard.?coded) (?:values?|numbers?)\b|\b(?:as|into|to|only) values?\b|\bvalues only\b|\bhard.?code\b/i;
export type Undone = Extract<BookChange, { kind: 'undo' }>;
export const isUndo = (one: BookChange): one is Undone => one.kind === 'undo';
/** The sheet that a change makes, and the one it is on. */
export const madeBy = (one: BookChange): string | undefined =>
  one.kind === 'sheet' ? one.name : one.kind === 'summary' ? one.onNew : undefined;
/** Operations that make a sheet. */
export const isMaker = ({ op }: Fields) => ['summarize', 'copy', 'sheet'].includes(String(op));

/** Rows that were to go and are still there. */
export interface LeftRows {
  what: 'repeated' | 'empty';
  area: Area;
  rows: number[];
}
/** The same for the model, with what takes them out. */
export function leftIn({ what, area, rows }: LeftRows): string {
  const named = rows
    .slice(0, 6)
    .map((row) => addressOf({ ...area, top: row, bottom: row, left: 1, right: MOST_COLUMNS }))
    .join(' and ');
  const all = named + (rows.length > 6 ? ` and ${rows.length - 6} more` : '');
  const table = JSON.stringify(addressOf(area));
  const several = rows.length > 1;
  return what === 'repeated'
    ? `${all} repeat${several ? '' : 's'} other rows, and no operation takes them out. If the person wants that, add {"op":"dedupe","table":${table}}.`
    : `${all} ${several ? 'are' : 'is'} empty, and no operation takes ${several ? 'them' : 'it'} out. If the person wants that, add {"op":"delete","table":${table},"rows":"empty"}.`;
}

/** What is known of a request, and of the workbook it is about. */
export interface Known {
  words: string;
  turns: PastTurn[];
  context: MaterialContext;
  /** The workbook as it is, and as it was at the beginning. */
  read: BookRead;
  first: BookRead;
  /** Nothing but these cells may be seen and changed. */
  only?: Area[];
  /** Changes that were made for it already. */
  made: BookChange[];
  /** What the model asked to see. */
  looked?: string;
}
/** A request, to hold changes against. */
export class Wanted {
  constructor(private readonly known: Known) {}

  /** Whether the request only asks something. */
  get question(): boolean {
    return asksOfBook(this.known.words);
  }

  /** Values that would take the place of formulas, though nobody asked for that. */
  lostFormulas(changes: BookChange[]) {
    if (AS_VALUES.test(this.meant)) return [];
    return changes.flatMap((one) => (one.kind === 'set' && one.lost ? [one] : []));
  }

  /** What would be deleted though nobody asked for something to go. */
  unasked(changes: BookChange[], read: BookRead): BookChange[] {
    const { meant } = this;
    // “Clean up” and “remove duplicates” mean no column that has something in it.
    const said = meant.replace(OF_CLUTTER, ' ');
    if (GONE.test(said.replace(OF_LOOKS, ' '))) return [];
    const mayTidy = [TIDY, REPEATED, EMPTY, GONE].some((words) =>
      words.test(meant.replace(OF_LOOKS, ' ')),
    );
    return changes.filter((one) => {
      if (GONE.test(said) && (one.kind === 'unchart' || this.isNamed(one, read))) return false;
      if (one.kind === 'delete') return !mayTidy || !this.isClutter(one, read);
      return one.kind === 'drop' || one.kind === 'unchart';
    });
  }

  /** Whether the request names the columns or the sheet that a change deletes. */
  private isNamed(one: BookChange, { blocks }: BookRead): boolean {
    const words = this.meant.toLowerCase();
    const names =
      one.kind === 'drop'
        ? [one.name]
        : one.kind === 'delete' && one.what === 'columns'
          ? (blocks.get(one.sheet) ?? []).flatMap(({ columns }) =>
              columns
                .filter(({ column }) =>
                  one.areas.some(({ left, right }) => column >= left && column <= right),
                )
                .map(({ name }) => name),
            )
          : [];
    return names.length > 0 && names.every((name) => name && words.includes(name.toLowerCase()));
  }

  /** Whether nothing is lost with some rows or columns: they are empty, or come twice. */
  private isClutter(
    { what, sheet, areas }: Extract<BookChange, { kind: 'delete' }>,
    { grids, blocks }: BookRead,
  ): boolean {
    if (what === 'repeated' || what === 'empty') return true;
    const grid = grids.get(sheet);
    const header = blocks.get(sheet)?.[0]?.header ?? 0;
    return Boolean(
      grid &&
      areas.every((area) => grid.isFree(what === 'columns' ? { ...area, top: header + 1 } : area)),
    );
  }

  /** Whether a chart was asked for that nothing makes, now or in what is left. */
  lacksChart(changes: BookChange[], { more }: GivenAnswer): boolean {
    const { words } = this.known;
    const all = [...changes, ...this.known.made];
    return (
      changes.length > 0 &&
      !more &&
      CHART.test(words) &&
      !NO_CHART.test(words) &&
      !all.some(({ kind }) => ['chart', 'rechart', 'unchart', 'undo'].includes(kind))
    );
  }

  /** Whether a total was asked for, and nothing adds anything up. */
  lacksTotal(changes: BookChange[], { more }: GivenAnswer): boolean {
    const all = [...changes, ...this.known.made];
    const isTotal = ({ kind, steps }: BookChange) =>
      ['total', 'summary', 'sheet', 'undo'].includes(kind) ||
      steps.some(
        (step) =>
          step.do === 'write' &&
          step.cells
            .flat()
            .some((one) => typeof one === 'string' && one.startsWith('=') && ADDS_UP.test(one)),
      );
    return changes.length > 0 && !more && TOTALS.test(this.known.words) && !all.some(isTotal);
  }

  /** Rows that are put in where a column was asked for. */
  rowsForColumn(changes: BookChange[]): BookChange | undefined {
    const { words } = this.known;
    if (!COLUMN.test(words) || ROW.test(words)) return undefined;
    const rows = changes.filter(
      (one) => one.kind === 'rows' || (one.kind === 'insert' && !isColumns(one.area)),
    );
    const makes = ['column', 'set', 'insert', 'sheet', 'summary'];
    const isNew = (one: BookChange) =>
      makes.includes(one.kind) && !rows.includes(one) && !(one.kind === 'set' && one.over);
    return changes.some(isNew) ? undefined : (rows[0] ?? this.writtenOver(changes)[0]);
  }

  /**
   * Changes of a column that goes by its letter, where the request and the answer speak of another
   * one: a model counts letters badly.
   */
  otherColumns(
    changes: BookChange[],
    operations: unknown[],
    { say, think }: GivenAnswer,
    read: BookRead,
  ): { op: number; text: string }[] {
    const words = [this.known.words, think, say].join('\n');
    return changes.flatMap((one) => {
      const found = this.meantColumn(one, operations, words, read);
      if (!found) return [];
      const { area, own, other, body } = found;
      const there = addressOf({ ...body, left: other.column, right: other.column });
      return [
        {
          op: one.op,
          text: `${addressOf(area)} is the column “${own.name}”, and you speak of “${other.name}”, which is ${there}. Call a column by its name, such as ${sheetPrefix(area.sheet)}${other.name}. Keep it only if “${own.name}” is meant.`,
        },
      ];
    });
  }

  /**
   * The column that some words mean, where a change goes by letters and is about one that they
   * don't speak of. What its formula reads is no place for what that gives.
   */
  meantColumn(one: BookChange, operations: unknown[], words: string, { blocks }: BookRead) {
    const { range } = fieldsOf(operations[one.op]);
    const [area, ...more] = 'areas' in one ? one.areas : 'area' in one ? [one.area] : [];
    if (!OF_CELLS.includes(one.kind) || typeof range !== 'string' || !parseArea(range, ''))
      return undefined;
    if (!area || more.length || area.left !== area.right || area.top === area.bottom)
      return undefined;
    const block = blocks.get(area.sheet)?.find(({ body }) => overlaps(body, area));
    const own = block?.columns.find(({ column }) => column === area.left);
    const letter = columnName(area.left);
    const isMeant = new RegExp(`(?:^|[^A-Za-z])${letter}(?:\\s*列|\\d|:|\\b)`);
    if (!block || !own?.name || speaksOf(words, own.name) || isMeant.test(this.known.words))
      return undefined;
    const formula = one.kind === 'set' ? one.formula : undefined;
    const reads = formula
      ? referencesIn(formula, area.sheet).flatMap(({ sheet, left }) =>
          sheet === area.sheet ? [left] : [],
        )
      : [];
    const spoken = (all: string) =>
      block.columns
        .filter(({ name, column }) => name && column !== own.column && speaksOf(all, name))
        .filter(({ column }) => !reads.includes(column))
        // “Date” is in “End date” as well.
        .sort((a, b) => b.name.length - a.name.length)[0];
    const other = spoken(this.known.words) ?? spoken(words);
    return other && { area, own, other, body: block.body };
  }

  /** Columns that become something else, though nobody spoke of them. */
  overwritten(
    changes: BookChange[],
    { blocks }: BookRead,
  ): { op: number; column: string; area: Area; count: number }[] {
    const { turns, made, read } = this.known;
    const said = [this.meant, ...turns.slice(-1).map(({ words }) => words)].join('\n');
    const selected = selectedAreas(read).filter((area) => sizeOf(area) > 1);
    return changes.flatMap((one) => {
      if (one.kind !== 'set' || one.area.left !== one.area.right) return [];
      const { area, over: count = 0 } = one;
      const block = blocks.get(area.sheet)?.find(({ body }) => overlaps(body, area));
      const own = block?.columns.find(({ column }) => column === area.left);
      if (!own?.name || count < 3 || count * 2 < own.filled) return [];
      // What it made for the request itself it may make otherwise.
      const isOwn = made.some(
        (other) =>
          madeBy(other) === area.sheet ||
          (other.kind === 'column' && other.name === own.name && other.area.sheet === area.sheet),
      );
      const isMeant =
        isOwn || speaksOf(said, own.name) || selected.some((other) => overlaps(other, area));
      return isMeant ? [] : [{ op: one.op, column: own.name, area, count }];
    });
  }

  /** What is written over other contents, though the request only wants something added. */
  writtenOver(changes: BookChange[]) {
    const { meant } = this;
    if (!ADDS.test(meant) || ALTERS.test(meant)) return [];
    return changes.flatMap((one) => (one.kind === 'set' && one.over ? [one] : []));
  }

  /** Empty cells that get something, though nobody spoke of any. */
  filledIn(changes: BookChange[]): { op: number; cells: CellChange[] }[] {
    if (GAPS.test(this.meant)) return [];
    return changes.flatMap((one) => {
      const cells = one.kind === 'clean' ? one.cells.filter(({ from }) => from === null) : [];
      return cells.length ? [{ op: one.op, cells }] : [];
    });
  }

  /** Labels that become others, where they are only to be alike and the request names neither. */
  mergedLabels(changes: BookChange[]) {
    const { meant } = this;
    if (!ALIKE.test(meant)) return [];
    const last = this.known.turns.slice(-1).map(({ words }) => words);
    const words = [meant, ...last].join('\n');
    return changes
      .flatMap(({ op, merged = [] }) => merged.map((one) => ({ op, ...one })))
      .filter(({ from, to }) => !namesLabel(words, from) && !namesLabel(words, to))
      .sort((a, b) => b.count - a.count);
  }

  /** The selected cells that a request is about: several, and it names no others. */
  private get aboutSelection(): Area[] {
    const { words } = this.known;
    const { grids, blocks, info } = this.known.read;
    if (this.known.only || this.known.made.length || PLACES.test(words)) return [];
    const areas = selectedAreas(this.known.read).filter(
      (area) => !grids.get(area.sheet)?.isFree(area),
    );
    // One cell stands for its table, and so do all of its rows.
    if (areas.reduce((sum, area) => sum + sizeOf(area), 0) < 2) return [];
    const all = [...blocks.values()].flat();
    if (areas.some((area) => all.some(({ body }) => contains(area, body)))) return [];
    const names = [
      ...info.sheets.flatMap(({ name, tables }) => [name, ...tables.map((one) => one.name)]),
      ...all.flatMap(({ columns }) => columns.map(({ name }) => name)),
    ];
    return names.some((name) => speaksOf(words, name)) ? [] : areas;
  }

  /** Columns of the selected cells with numbers that a calculation leaves out. */
  leftOfSelection(changes: BookChange[]): Area[] {
    const cells = changes.flatMap((one) => (one.kind === 'compute' ? [one.area] : []));
    const { grids } = this.known.read;
    const areas = this.aboutSelection;
    if (!cells.some((one) => areas.some((area) => overlaps(area, one)))) return [];
    return areas.flatMap((area) => {
      const grid = grids.get(area.sheet)!;
      return Array.from({ length: area.right - area.left + 1 }, (_, i) => {
        const column = area.left + i;
        return { ...area, left: column, right: column };
      }).filter((own) => {
        const { top, bottom, left } = own;
        const isNumber = (row: number) =>
          typeof grid.value(row, left) === 'number' && !grid.formula(row, left);
        const rows = Array.from({ length: Math.min(bottom, grid.area.bottom) - top + 1 });
        return !cells.some((one) => overlaps(one, own)) && rows.some((_, i) => isNumber(top + i));
      });
    });
  }

  /** Changes that leave the selected cells for others, where the request names none at all. */
  besideSelection(changes: BookChange[]): BookChange[] {
    const areas = this.aboutSelection;
    if (!areas.length) return [];
    return changes.filter((one) => {
      const isOther =
        one.kind === 'set'
          ? Boolean(one.over ?? one.lost)
          : one.kind === 'delete'
            ? one.what === 'rows' || one.what === 'columns'
            : one.kind === 'replace' || OF_CELLS.includes(one.kind);
      return isOther && touched(one).every((area) => !areas.some((own) => overlaps(own, area)));
    });
  }

  /** Whether something was to go on a new sheet that nothing makes, now or in what is left. */
  lacksSheet(changes: BookChange[], operations: unknown[], { more }: GivenAnswer): boolean {
    const { words } = this.known;
    const all = [...changes, ...this.known.made];
    return (
      changes.length > 0 &&
      !more &&
      NEW_SHEET.test(words) &&
      !NO_SHEET.test(words) &&
      !operations.map(fieldsOf).some(isMaker) &&
      !all.some((one) => one.kind === 'undo' || madeBy(one) !== undefined)
    );
  }

  /** Summaries with one group only, for a condition that the conversation doesn't speak of. */
  narrowed(changes: BookChange[], operations: unknown[], { blocks }: BookRead) {
    const { words, turns } = this.known;
    const said = [words, ...turns.slice(-2).map((turn) => turn.words)].join('\n').toLowerCase();
    return changes.flatMap((one) => {
      if (one.kind !== 'summary' || one.groups > 1) return [];
      const { by, where } = fieldsOf(operations[one.op]);
      const block = blocks.get(one.from.sheet)?.find(({ area }) => overlaps(area, one.from));
      const own = block && columnNamed(block, [by].flat()[0]);
      const found = plainWhere(where).find(
        ({ column, is }) =>
          own !== undefined &&
          columnNamed(block!, column) === own &&
          is !== undefined &&
          !said.includes(String([is].flat()[0]).trim().toLowerCase()),
      );
      return found
        ? [{ op: one.op, to: one.area.sheet, column: String(found.column), is: String(found.is) }]
        : [];
    });
  }

  /** New sheets that have numbers of other sheets in them, written out. */
  writtenOut(
    changes: BookChange[],
    operations: unknown[],
  ): { op: number; name: string; from: string[] }[] {
    if (AS_VALUES.test(this.meant) || INVENTED.test(this.meant)) return [];
    const { grids } = this.known.read;
    return changes.flatMap((one) => {
      // A copy of rows has them on purpose.
      if (one.kind !== 'sheet' || fieldsOf(operations[one.op]).op !== 'sheet') return [];
      const numbers = new Set(one.entries.flat().filter((entry) => typeof entry === 'number'));
      if (numbers.size < 6) return [];
      const found = new Set<unknown>();
      const from = [...grids].flatMap(([name, grid]) => {
        const own = grid.entries(grid.area).flat();
        const some = own.filter((value) => numbers.has(value as number));
        some.forEach((value) => found.add(value));
        return some.length ? [name] : [];
      });
      // One or two may be there by chance, or be worked out.
      return found.size >= numbers.size * 0.9 ? [{ op: one.op, name: one.name, from }] : [];
    });
  }

  /** Repeated and empty rows that the request or the answer names, and that nothing takes out. */
  stillThere(changes: BookChange[], say: string): LeftRows[] {
    const { blocks, info } = this.known.read;
    const goes = (what: string, sheet: string) =>
      changes.some((one) => one.kind === 'delete' && one.what === what && one.sheet === sheet);
    const named = (words: RegExp) =>
      words.test(this.known.words) || (DONE.test(say) && words.test(say));
    const about = new Set([info.active, ...changes.flatMap(({ at }) => at?.sheet ?? [])]);
    return [...about].flatMap((sheet) =>
      (blocks.get(sheet) ?? []).flatMap(({ area, duplicates, emptyRows }): LeftRows[] => [
        ...(duplicates.length && named(REPEATED) && !goes('repeated', sheet)
          ? [{ what: 'repeated' as const, area, rows: duplicates }]
          : []),
        ...(emptyRows.length && named(EMPTY) && !goes('empty', sheet)
          ? [{ what: 'empty' as const, area, rows: emptyRows }]
          : []),
      ]),
    );
  }

  /** All that a number can be from, besides the cells: the messages and the files. */
  get sources(): string[] | undefined {
    const { words, turns, context } = this.known;
    // What the model reads in a picture can't be looked up here.
    if (context.includeImages && context.materials.some(({ image }) => image)) return undefined;
    return [
      words,
      ...turns.flatMap((turn) => [turn.words, turn.say]),
      ...partsOf(context.materials),
      ...(this.known.looked ? [this.known.looked] : []),
    ];
  }

  /** Numbers in new cells that nothing the model was shown accounts for. */
  fromNowhere(changes: BookChange[]): string[] {
    const { sources } = this;
    return sources
      ? unheardNumbers(changes, sources, this.known.read, { examples: this.mayInvent })
      : [];
  }

  /** Whether a new sheet may have example numbers: a plan, a template, or nothing to go by. */
  get mayInvent(): boolean {
    return INVENTED.test(this.meant) || numbersIn(this.known.first).size === 0;
  }

  /** The same in an answer to a question. */
  unfounded(say: string, read = this.known.read): string[] {
    const { sources } = this;
    if (!sources || !say) return [];
    return unfounded(say, [...sources, bookListing(read)], read);
  }

  /** Figures that an answer gives for what its changes bring about, and that they don't. */
  misstated(say: string, operations: unknown[], { changes, before, after }: Resolved): string[] {
    const { sources } = this;
    // What can't be worked out here may well be what it says.
    if (!sources || !changes.length || [...after.grids.values()].some((one) => one.hasUnknown))
      return [];
    const told = [
      ...[...sources, JSON.stringify(operations), ...changes.map(noted)],
      ...[before, after].map((read) => bookListing(read)),
    ];
    return misstated(say, told, before, after);
  }

  /** The request, and with a yes what it agrees to. */
  get meant(): string {
    const { words, turns } = this.known;
    const last = turns[turns.length - 1];
    return YES.test(words) && last ? `${words}\n${last.words}\n${last.say}` : words;
  }
}
