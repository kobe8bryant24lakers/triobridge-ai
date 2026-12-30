import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { asksNothing, asksOfBook, undoAsked, undoesMore } from '../../core/intent';
import { ModelError } from '../../core/model-client';
import type { ChatMessage, CompletionPurpose } from '../../core/types';
import type { MaterialContext } from '../../presentation/types';
import {
  addressOf,
  cellAt,
  columnName,
  contains,
  isColumns,
  MOST_COLUMNS,
  overlaps,
  parseArea,
  referencesIn,
  sheetPrefix,
  shifted,
  sizeOf,
  type Area,
  type Shift,
} from '../../workbook/refs';
import type { Step as BookStep, WorkbookAccess } from '../../workbook/types';
import { readGiven, type GivenAnswer } from '../shared/answer';
import {
  correction,
  misread,
  TOO_LONG,
  type PastTurn,
  type Progress,
} from '../shared/conversation';
import { partsOf } from '../shared/figures';
import { check, secondsSince } from '../shared/time';
import { ASKS, DONE, YES } from '../shared/words';
import { applyChanges, followed, takeBack, type Applied, type Back } from './apply';
import {
  fieldsOf,
  operationsIn,
  resolveChanges,
  touched,
  type BookAbilities,
  type BookChange,
  type Fields,
  type Found,
  type Resolved,
} from './changes';
import { columnNamed, plainWhere } from '../../workbook/query';
import { Draft } from './draft';
import { hasExamples, misstated, numbersIn, unfounded, unheardNumbers } from './figures';
import { askedFor, eachOf, lookUp, onlySeen, sheetsNeeded } from './look';
import { bookListing, namedCells, type NamedCells } from './map';
import { noted, placeOf } from './noted';
import { changeText } from './wording';
import { bookMessages, type Question } from './prompt';
import { completeSheets, readBook, selectedAreas, type BookRead } from './read';
import { brokenCells, drift, idleFormulas, tellBroken, type Broken } from './review';

/** How often the model is asked for one request at most. */
const MOST_ROUNDS = 12;
/** How often it may ask to see something before it answers. */
const MOST_LOOKS = 5;
/** How often an answer goes back to be corrected before what can be made of it is made. */
const MOST_CORRECTIONS = 2;
/** How often the result is put right after a look at it. */
const MOST_REPAIRS = 2;
/** How often the model may promise more without a change. */
const MOST_PROMISES = 2;

/** Changes the person decides on. */
export interface Proposal {
  changes: BookChange[];
  /** Those that aren't ticked, by ID. */
  left?: string[];
}
/** Changes that were made in one go. */
export interface Round {
  /** The operations they came from, and what had moved since the model saw the workbook. */
  from?: { operations: unknown[]; shifts: Shift[] };
  changes: BookChange[];
  undo: Back[];
}
/**
 * Why an answer goes back: something can't be done, it goes beyond the selected cells, there would
 * be new errors, formulas would become values, numbers have no source, there are no changes, or
 * something would be deleted that nobody asked for.
 */
export type Why =
  | ('cannot' | 'beyond' | 'errors' | 'values' | 'unknown' | 'empty' | 'gone')
  /** Repeated or empty rows that the request names are still there. */
  | 'left'
  /** A formula gives nothing in any row. */
  | 'idle'
  /** Instead of an answer it says what it is going to do, or has done. */
  | 'question'
  /** It is like that already. */
  | 'needless'
  /** The request wants a chart, or a column, and there is none. */
  | 'chart'
  | 'column'
  /** Something is only to be added, and it would be written over what is there. */
  | 'over'
  /** It is about another column than what the answer speaks of. */
  | 'other'
  /** It is about other cells than those that are selected, though the request names none. */
  | 'selection'
  /** Two labels that say different things would become one. */
  | 'labels'
  /** The request wants something on a new sheet, and there is none. */
  | 'sheet'
  /** One figure would stand in every row of a new column. */
  | 'single'
  /** Numbers of other sheets are written out on a new one, and won’t follow them. */
  | 'copied'
  /** A condition that nobody spoke of leaves a single group of a summary. */
  | 'narrow'
  /** What it says of its changes isn't what they come to. */
  | 'claim'
  /** Amounts were to have the sign of a currency, and don’t. */
  | 'sign';
/** Why changes wait for the person, in Auto-edit too. */
export type Asks =
  /** The request is a question. */
  | { kind: 'question' }
  /** It would delete what nobody asked to delete. */
  | { kind: 'gone' }
  /** It can't be taken back: a sheet or a chart that goes. */
  | { kind: 'final'; names: string[] }
  | { kind: 'values'; count: number }
  /** What is there would be written over, where something is only to be added. */
  | { kind: 'over'; count: number }
  /** A column would be written over, and the request names another one. */
  | { kind: 'other'; column: string; named: string; count: number }
  /** One label would become another, in so many cells, and so many others would as well. */
  | { kind: 'labels'; from: string; to: string; count: number; others: number }
  /** Numbers are from nowhere. */
  | { kind: 'unknown'; figures: string[] };

/** What is wrong with an answer, in the model's terms. */
interface Problem {
  why: Why;
  text: string;
  figures?: string[];
  /** It is only asked about once, however often the answer went back before. */
  once?: boolean;
  /** The changes it is about, by the place of their operation. */
  about?: number[];
}
/** A step of the thought process: what was read, looked up, thought, checked and made. */
export type Step =
  | { kind: 'read'; sheets: number; cells: number; selected?: string; only?: boolean }
  /** Figures and cells that the model asked for. */
  | { kind: 'looked'; count: number }
  /** What the model says of how it decides, and how long it took. */
  | { kind: 'thought'; text: string; seconds: number }
  /** Its changes went back to it, and why. */
  | { kind: 'returned'; why: Why[]; figures?: string[] }
  /** Its answer couldn't be read. */
  | { kind: 'misread' }
  /** Changes were made, and so many things don't look right after them. */
  | { kind: 'made'; changes: number; issues: number }
  /** What earlier requests changed was taken back. */
  | { kind: 'undone'; requests: number };

export interface TurnState {
  phase: 'reading' | 'thinking' | 'looking' | 'changing' | 'checking' | 'waiting' | 'done';
  /** While changing: how many of the changes are made. */
  progress?: { done: number; all: number };
  /** What was read. */
  book?: { sheets: number; cells: number; selected?: string; only?: boolean };
  steps: Step[];
  /** The model's words: the latest, and those of the parts before it. */
  say: string;
  earlier: string[];
  rounds: Round[];
  proposal?: Proposal;
  asks?: Asks;
  /** What doesn't look right after the changes. */
  issues: Broken[];
  /** Changes the model asked for that weren't made, and the like, in words. */
  omitted: (() => string)[];
  /** The person turned the changes down. */
  discarded?: boolean;
  /**
   * The turn's changes were taken back, but for cells changed since and what has to stay. What was
   * there before them may be lost, or a later request made something else in their place.
   */
  undone?: { left: number; stays: string[]; lost?: boolean; replaced?: boolean };
}
export interface TurnOptions {
  words: string;
  /** Changes are made without asking. */
  automatic: boolean;
  turns: PastTurn[];
  /** The same turns, to take back what they changed. */
  earlier?: BookTurn[];
  access: WorkbookAccess;
  context: MaterialContext;
  /** Nothing but the selected cells may be seen and changed. */
  onlySelected?: boolean;
  request: (
    messages: ChatMessage[],
    signal: AbortSignal,
    purpose?: CompletionPurpose,
  ) => Promise<string>;
  onChange: (state: TurnState) => void;
}

/** An answer, what is to be done after it, and what is wrong with that. */
interface Attempt {
  answer: GivenAnswer;
  /** Its operations, as they were worked out. */
  operations: unknown[];
  resolved: Resolved;
  problems: Problem[];
}
/** What the person loses, and is asked about first. */
const HARMS: Asks['kind'][] = ['gone', 'values', 'over', 'other', 'labels'];
/** What is wrong with a part of an answer only: the rest of it is right as it is. */
const PARTIAL: Why[] = ['cannot', 'beyond', 'errors', 'idle', 'values', 'unknown'];
/** What an operation is about, to tell whether another one is meant to take its place. */
const targetOf = (operation: unknown) => {
  const { op, range, cell, name, to, table, data, title, sheet, from } = fieldsOf(operation);
  return JSON.stringify([op, name ?? to ?? range ?? cell ?? title ?? table ?? data ?? from, sheet]);
};
/**
 * The operations of an answer with what was right in the one before, which had to be corrected in
 * a part. A model often gives that part only, though it is asked for all.
 */
function completed(next: unknown[], before?: Attempt): unknown[] {
  if (!before || !next.length) return next;
  const { problems, resolved, operations } = before;
  if (problems.some(({ why }) => !PARTIAL.includes(why))) return next;
  const wrong = new Set([
    ...problems.flatMap(({ about = [] }) => about),
    ...resolved.beyond.map(({ op }) => op),
  ]);
  const nameOf = (operation: unknown) => fieldsOf(operation).op;
  const names = [...wrong].map((op) => nameOf(operations[op]));
  // More than was wrong, and nothing of its kind: that is another way to do it all.
  if (wrong.size && next.length > wrong.size && !next.some((one) => names.includes(nameOf(one))))
    return next;
  const again = new Set(next.map(targetOf));
  const kept = resolved.changes
    .map(({ op }) => op)
    .filter((op, i, all) => all.indexOf(op) === i && !wrong.has(op))
    .map((op) => operations[op])
    .filter((one) => !again.has(targetOf(one)));
  return kept.length && next.length < operations.length ? [...kept, ...next] : next;
}

/** Words that ask for something to go, or that say it is too much. */
const GONE =
  /删|去掉|去除|移除|拿掉|撤掉|不要|不需要|清除|剔除|多余|只留|只保留|\b(?:delete|remove|drop|discard|get rid|leave out|cut|without|redundant|unnecessary|keep only|only keep)\b|\btake\b.{0,30}\b(?:out|away|off)\b/i;
/** The same said only of what is there twice, or of nothing: repeated and empty rows, spaces. */
const OF_CLUTTER =
  /(?:删除?掉?|去掉?|去除|清除|移除|剔除|不要|\b(?:remove|delete|drop|get rid of|take out|strip|cut)\b)(?:\s|所有的?|全部的?|多余的?|the|all|any|and|extra|stray)*(?:重复|空行|空白|空格|空列|duplicat|repeated|double|empty|blank|(?:white)?spaces?\b)[^，。,.;；]*/gi;
/** The same said of looks, pictures and formulas: no row has to go for that. */
const OF_LOOKS =
  /(?:不要|不需要|不用|别用|去掉|去除|删除?掉?|移除|取消|清除|\b(?:remove|delete|drop|without|no|get rid of|take (?:out|away|off)|clear|don['’]t (?:want|need|use))\b)(?:\s|那个|这个|这些|所有的?|全部的?|任何|\b(?:the|all|any|those|these|that|this|an?)\b)*(?:条件格式|格式|颜色|底色|背景色?|高亮|图表?|[柱条线饼环形]+图|公式|函数|边框|加粗|粗体|小数|千分位|货币符号|百分号|筛选|冻结|(?:conditional )?format\w*|colou?rs?|colou?ring|highlight\w*|shading|fills?|charts?|graphs?|formulas?|borders?|bold|decimals?|filters?)[^，。,.;；]*?(?=[，。,.;；]|和|并|\band\b|$)/gi;
/** “No colors, …”, “不要条件格式，……”: what was changed last isn’t wanted. */
const TURNS_DOWN =
  /(?:^|[，。,；;！!.])\s*(?:请|我)?\s*(?:不要|不用|不需要|不想要|别|去掉|取消|不是[要让]|没[让要叫])|(?:^|[,.;!])\s*(?:please\s+)?(?:no\b|not (?:that|this|like|an?|the)\b|undo|remove|(?:i\s+)?(?:do|did)(?:n['’]?t| not) (?:want|need|ask|mean))/i;
/** What can be turned down by its name, and the changes that make it. */
const BY_NAME: [words: RegExp, kinds: BookChange['kind'][]][] = [
  [
    /格式|颜色|底色|背景色|高亮|标[红黄绿]|\b(?:colou?rs?|colou?ring|highlight\w*|shading|format\w*)\b/i,
    ['highlight', 'format'],
  ],
  [/图表?|\b(?:charts?|graphs?|plots?)\b/i, ['chart', 'rechart']],
  [/筛选|过滤|\bfilter\w*\b/i, ['view']],
];
/** To leave something as it is doesn’t turn it down. */
const LEAVES =
  /(?:不要|别|不用|不必|无需)(?:再)?(?:改|动|变|调)|\b(?:don['’]?t|do not|without) (?:chang|touch|alter|modif|edit)/i;
/** Words for what is in a workbook, where an answer says that it was made. */
const IN_BOOK =
  /工作表|新表|表里|表格|单元格|列|图表|\b(?:sheet|tab|table|column|chart|cells?|rows?)\b/i;
/** Words that mean rows that come twice, and rows with nothing in them. */
const REPEATED = /去重|重复|\b(?:duplicat\w*|dedup\w*|repeated)\b/i;
const EMPTY = /空行|空白行|\b(?:empty|blank) (?:rows?|lines?)\b/i;
const TIDY = /清理|整理|清洗|\b(?:clean|tidy)\b/i;
/** A picture of figures, and one that is to go or to stay as it is. */
const CHART = /图表|[柱条线饼环形积点]图|画[^，。]{0,8}图|作图|\b(?:charts?|graphs?|plot)\b/i;
const NO_CHART =
  /(?:删|去掉|移除|不要|不用|不需要|别)[^，。]{0,8}图|图[^，。]{0,6}(?:删|去掉|不要|不变)|\b(?:remove|delete|drop|take|without|no|don['’]t)\b[^,.;]{0,24}\b(?:chart|graph|plot)/i;
/** A new column that is asked for, and words that mean a row. */
const COLUMN =
  /(?:[加添补]|新增|增加|插入)[^，。,；;]{0,10}列|\b(?:add|insert|new|create|append)\b[^,.;]{0,40}\bcolumns?\b/i;
const ROW = /行|\b(?:rows?|lines?)\b/i;
/** Currencies as they are asked for, and their signs. */
const CURRENCIES: [words: RegExp, sign: string][] = [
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
/** What is still to be done, as an answer puts it. */
const TO_DO = /还[要需没剩]|接下来|然后|剩下|\b(?:still|left|remain\w*|next|then|to do)\b/i;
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
/** Words that say of numbers that they stand for others. */
const EXAMPLES =
  /示例|样例|举例|例子|占位|假设|\b(?:example|sample|placeholder|illustrative|made.up|assum\w+)/i;
/** Words that want what formulas give instead of them. */
const AS_VALUES =
  /[转变换改][成为换]?(?:固定|静态)?(?:数值|值|常量)|只[留保][留存]?(?:数值|结果|值)|去掉公式|不要公式|(?:粘贴|贴)[^，。]{0,3}值|\b(?:plain|static|fixed|hard.?coded) (?:values?|numbers?)\b|\b(?:as|into|to|only) values?\b|\bvalues only\b|\bhard.?code\b/i;
/** An announcement: it comes to nothing, since every answer is the last one until the next request. */
const WILL = /\bI(?:['’]ll| will|['’]m going to| am going to)\b|我(?:会|将|来|先|马上)|接下来/i;
/** Thoughts about an answer that went back, not about the workbook. */
const ABOUT_FORM =
  /\b(?:previous|last|earlier|first) (?:attempt|answer|reply|response|try)\b|\bJSON\b|['"‘“`](?:set|column|append|clean|compute|dedupe|summarize|undo|op)['"’”`]|\b(?:set|column|append|clean|summarize) operation|\b(?:fixed|corrected) the (?:error|approach|answer|operation)|(?:set|column|summarize|op) ?(?:操作|指令)|字段|上一?[轮次]的?(?:尝试|回[复答])|之前的(?:尝试|回[复答])|刚才的尝试|无法应用/i;
const OPERATION = `['"‘“]?(?:set|column|append|total|clean|replace|compute|sort|dedupe|delete|insert|format|highlight|options|table|view|summarize|chart|sheet|rename|undo)['"’”]?`;
/** “使用 set 操作”, “using the column operation”: ways to name an operation, to be left out. */
const NAMES = [
  `(?:使用|通过|利用|采用|用)\\s*${OPERATION}\\s*(?:操作|指令|命令)(?:来|，)?\\s*`,
  `\\s*\\b(?:using|with|via|through) (?:the |an? )?${OPERATION}(?: and (?:the )?${OPERATION})? operations?\\b`,
  `\\b(?:use )?the ${OPERATION} operations? to `,
].map((name) => new RegExp(name, 'gi'));
const plainly = (text: string) => NAMES.reduce((words, name) => words.replace(name, ''), text);

const operationsOf = ({ changes }: GivenAnswer): unknown[] =>
  Array.isArray(changes) ? changes : [];
/** Whether an answer meant to change something. */
const asksForChanges = (answer: GivenAnswer) =>
  answer.broken.length > 0 || operationsOf(answer).length > 0;
const claims = (answer: GivenAnswer) => !asksForChanges(answer) && DONE.test(answer.say);
type Undone = Extract<BookChange, { kind: 'undo' }>;
const isUndo = (one: BookChange): one is Undone => one.kind === 'undo';
/** The sheet that a change makes, and the one it is on. */
const madeBy = (one: BookChange): string | undefined =>
  one.kind === 'sheet' ? one.name : one.kind === 'summary' ? one.onNew : undefined;
const sheetOf = (one: BookChange): string | undefined =>
  madeBy(one) ?? ('sheet' in one ? one.sheet : one.at?.sheet);
/** An operation that gives a chart that is there another kind or title. */
const changesChart = ({ op, name, data, values }: Fields) =>
  op === 'chart' && name !== undefined && data === undefined && values === undefined;
/** Operations that make a sheet. */
const isMaker = ({ op }: Fields) => ['summarize', 'copy', 'sheet'].includes(String(op));
/**
 * What an earlier request did on a sheet, for the one of that name that takes its place. Nothing
 * where it is about cells that may be others now.
 */
function onceMore(one: Fields, sheets: string[]): Fields | undefined {
  if (one.op === 'view') return one;
  if (one.op === 'chart') {
    const named = String(one.data ?? '');
    const data = parseArea(named, '')?.sheet ?? named;
    // All of the new table, however long it is.
    return changesChart(one) ? one : { ...one, data: data || sheets[0] };
  }
  const ranges = [one.range].flat().map((range) => parseArea(String(range ?? ''), ''));
  // A column by its name, or the names of all.
  const stays = ranges.every((area) => !area || (area.top === 1 && area.bottom === 1));
  return ['format', 'highlight'].includes(String(one.op)) && stays ? one : undefined;
}
const leftOut = (change: string) => `left out by the person: ${change}`;

/** The sign that amounts of money have in this workbook, or where nothing tells, that of the language. */
function currencyOf(read: BookRead, words: string): string {
  const counts = new Map<string, number>();
  for (const blocks of read.blocks.values())
    for (const { columns } of blocks)
      for (const { formats } of columns)
        for (const [code, count] of formats) {
          const sign = /[¥￥$€£₩₹]/.exec(code)?.[0];
          if (sign) counts.set(sign, (counts.get(sign) ?? 0) + count);
        }
  const [most] = [...counts].sort((a, b) => b[1] - a[1]);
  return most?.[0] ?? (/[\u3400-\u9fff]/.test(words) ? '¥' : '$');
}

/** The selected cells, as far as something is in them. */
function filledCells(read: BookRead): Area[] {
  const areas = selectedAreas(read).flatMap((area): Area[] => {
    const all = read.grids.get(area.sheet)?.area;
    if (!all || !overlaps(area, all) || read.grids.get(area.sheet)!.isFree(area)) return [];
    return [
      {
        ...area,
        top: Math.max(area.top, all.top),
        left: Math.max(area.left, all.left),
        bottom: Math.min(area.bottom, all.bottom),
        right: Math.min(area.right, all.right),
      },
    ];
  });
  if (!areas.length)
    throw new Error(
      t(
        '选中的单元格是空的。请选中有内容的单元格，或取消“只看选中的单元格”。',
        'The selected cells are empty. Select cells with something in them, or turn off “Selected cells only”.',
      ),
    );
  return areas;
}

/** Cells of a dropdown with something else in them than it offers. */
function notListed(list: string[], { sheet, top, left, bottom, right }: Area, read: BookRead) {
  const grid = read.grids.get(sheet);
  const found: Area[] = [];
  if (!grid) return found;
  for (let row = top; row <= Math.min(bottom, grid.area.bottom); row++)
    for (let column = left; column <= Math.min(right, grid.area.right); column++) {
      const value = grid.value(row, column);
      if (value !== null && !list.includes(String(value))) found.push(cellAt(sheet, row, column));
    }
  return found;
}

/** As much of what was proposed as goes along for later requests. */
const MOST_OFFERED = 6000;

/**
 * One request of the conversation, from reading the workbook to a look at the result. It asks the
 * model as often as the task needs, and shows what it does through `onChange`.
 */
export class BookTurn {
  state: TurnState = {
    phase: 'reading',
    steps: [],
    say: '',
    earlier: [],
    rounds: [],
    issues: [],
    omitted: [],
  };
  private readonly options: TurnOptions;
  /** The workbook when the request was sent, and as it is now. */
  private first?: BookRead;
  private read?: BookRead;
  /** Something was changed since it was read: there was no look at the result. */
  private behind = false;
  /** What has come and gone since the request was sent. */
  private shifts: Shift[] = [];
  /** Sheets that have to be read whole. */
  private readonly needed = new Set<string>();
  private asked = 0;
  private looks = 0;
  /** The figures that it would have put on a sheet instead of answering. */
  private wasShown = false;
  private corrections = 0;
  private repairs = 0;
  private promises = 0;
  /** What it was asked about already: the second answer counts. */
  private readonly askedAbout = new Set<Why>();
  /** Of answers that went back, the best so far. */
  private best?: Attempt;
  /** Earlier requests whose changes this one took back, the latest first, and in which way. */
  private tookBack: { turn: BookTurn; bare: boolean }[] = [];
  /** The workbook right before the first change. */
  private base?: BookRead;
  /** Charts that go with what an answer takes back, and that it doesn’t make again. */
  private lostCharts: string[] = [];
  /** An answer to a question that went back for its figures. */
  private doubted?: Attempt & { unknown: string[] };
  /** The answer that went back last. */
  private returned?: string;
  /** What the model thought first of this step, and what it said about the workbook. */
  private thought = '';
  private said = '';
  /** What it asked to see, answered, and what it was. */
  private looked?: string;
  private readonly shown = new Set<string>();
  /** An answer that went back, and why. It is over once something is applied. */
  private extra: ChatMessage[] = [];
  /** What is seen to be wrong after the changes, for the model to put right. */
  private problems: string[] = [];
  private repairing = false;
  /** The operations it has carried out, as they were given. */
  private readonly carried = new Set<string>();
  /** The operations of the proposal, or those that are being carried out. */
  private operations: unknown[] = [];
  /** How many changes they came to. */
  private count = 0;
  /** What the person left out of a proposal. */
  private readonly leftOut: string[] = [];
  /** What is proposed and not applied, as later requests know it. */
  private offered?: string;
  private more?: string;
  /** The selected cells, when a request is about nothing else. */
  private only?: Area[];
  /** What is still to be taken back, once Undo was pressed. */
  private back?: { undo: Back[]; left: number; stays: string[] };

  constructor(options: TurnOptions) {
    this.options = options;
  }

  private set(next: Partial<TurnState>) {
    this.state = { ...this.state, ...next };
    this.options.onChange(this.state);
  }
  private step(step: Step) {
    this.set({ steps: [...this.state.steps, step] });
  }
  /** Tells the person something, once. */
  private note(...notes: (() => string)[]) {
    const { omitted } = this.state;
    const said = new Set(omitted.map((note) => note()));
    this.set({ omitted: [...omitted, ...notes.filter((note) => !said.has(note()))] });
  }
  private speak(say: string) {
    const { say: before, earlier, rounds } = this.state;
    if (!say) return;
    this.set({
      say,
      ...(before && before !== say && rounds.length && { earlier: [...earlier, before] }),
    });
  }

  /** The workbook as it is now, with the sheets that are needed whole. */
  private async look(): Promise<BookRead> {
    const { access, words } = this.options;
    const read = await readBook(access, { words });
    if (this.read && this.read.info.id !== read.info.id) throw new Error(otherBook());
    return completeSheets(access, read, [...this.needed]);
  }
  /** Reads sheets whole that were only read in part. They are as they were when it was sent. */
  private async complete(names: string[]) {
    names.forEach((name) => this.needed.add(name));
    const { access } = this.options;
    const read = await completeSheets(access, this.read!, names);
    if (read === this.read) return;
    this.read = read;
    if (!this.state.rounds.length) this.first = read;
  }

  /**
   * Reads the workbook and does what is asked, or proposes it. It rejects when it is stopped or
   * something fails. Run again, it goes on from what is done.
   */
  async run(signal: AbortSignal): Promise<void> {
    const { words, onlySelected } = this.options;
    if (asksNothing(words)) {
      // Nothing is asked for. A model finds something to do all the same.
      const say = t(
        '不客气。还要改什么，接着说就行。',
        'You’re welcome. Just say what to change next.',
      );
      return this.set({ phase: 'done', say });
    }
    this.set({ phase: 'reading' });
    const read = await this.look();
    check(signal);
    this.first ??= read;
    this.read = read;
    this.behind = false;
    this.extra = [];
    this.repairing = false;
    const { info, grids } = read;
    if (onlySelected) this.only ??= filledCells(read);
    const { only } = this;
    const seen = only ? only.map(sizeOf) : [...grids.values()].map(({ area }) => sizeOf(area));
    const [selected] = only ?? [];
    const own = selected ? addressOf(selected, false) : info.selected[0];
    const book = {
      sheets: info.sheets.filter(({ hidden }) => !hidden).length,
      cells: seen.reduce((sum, one) => sum + one, 0),
      ...(own && { selected: own }),
      ...(only && { only: true }),
    };
    this.set({ book });
    this.step({ kind: 'read', ...book });
    // Nothing but Undo in words: that is what the button does, too.
    const back = undoAsked(words);
    // Each may have taken the place of others, which come again and can go as well.
    const count = (turns: BookTurn[]): number =>
      turns.reduce((sum, one) => sum + 1 + count(one.tookBack.map(({ turn }) => turn)), 0);
    const { takeable } = this;
    if (back && takeable.length && !this.state.rounds.length) {
      await this.takeBackEarlier(Math.min(back, count(takeable)));
      return this.set({ phase: 'done' });
    }
    await this.goOn(signal);
  }

  private async goOn(signal: AbortSignal): Promise<void> {
    const { words } = this.options;
    const { question } = this;
    // “No colors, I just want to know which one”: what was made goes, and the question stays.
    const turnsDown = question && TURNS_DOWN.test(words) && this.takeable.length > 0;
    while (this.asked < MOST_ROUNDS) {
      const answer = await this.ask(signal, { question, turnsDown });
      const given = operationsOf(answer);
      // What was carried out isn't done once more when a model gives its whole answer again.
      let operations = given.filter((one) => !this.carried.has(JSON.stringify(one)));
      if (given.length && !operations.length && !answer.broken.length && !answer.read.length) {
        this.more = undefined;
        break;
      }
      const wanted = eachOf(answer.read).filter((one) => !this.shown.has(askedFor(one)));
      if (wanted.length && !operations.length && this.looks < MOST_LOOKS) {
        await this.lookFor(wanted);
        check(signal);
        continue;
      }
      if (answer.read.length && !operations.length && !answer.say && this.firstTime('empty')) {
        const text = 'You have been shown all you ask for, under YOU ASKED TO SEE. Answer now.';
        this.sendBack(answer, [{ why: 'empty', text }]);
        continue;
      }
      operations = completed(operations, this.best);
      await this.complete(sheetsNeeded(operations, this.read!));
      check(signal);
      const made = await this.workOut(operations, answer, turnsDown);
      check(signal);
      const { resolved } = made;
      ({ operations } = made);
      const answers = question && !(turnsDown && resolved.changes.some(isUndo));
      if (this.repairing) {
        // Only what is seen to be wrong counts, and a look at the result follows anyway.
        Object.assign(resolved, { refused: [], beyond: [] });
        answer.more = undefined;
      }
      const problems = this.repairing
        ? []
        : this.foreseen(resolved, { answer, operations, question });
      const announces =
        operations.length > 0
          ? WILL.test(answer.say) || DONE.test(answer.say)
          : DONE.test(answer.say) && IN_BOOK.test(answer.say);
      // What it would put together on a sheet is what it has to see to answer.
      const figures = operations
        .map(fieldsOf)
        .flatMap(({ op, to: _to, name: _name, ...one }) =>
          op === 'summarize' || op === 'copy' ? [one] : [],
        );
      if (answers && figures.length && this.looks < MOST_LOOKS && !this.wasShown) {
        this.wasShown = true;
        await this.lookFor(figures);
        check(signal);
        continue;
      }
      if (answers && announces && this.firstTime('question')) {
        const text =
          'This is a question, and say only tells what you do. Answer it there, from what you are shown, and leave changes empty: what is wrong with the data doesn’t have to be put right first. What you don’t see, ask for in read, such as {"from":"Sales","sort":"-Revenue","first":10} or {"from":"Sales","by":"Region","show":"sum Revenue"}.';
        this.sendBack(answer, [{ why: 'question', text }]);
        continue;
      }
      if (answers) {
        // It is answered at once. What the model would change waits for a click.
        let take = { answer, operations, resolved, problems, unknown: this.unfounded(answer.say) };
        if (take.unknown.length && this.firstTime('unknown')) {
          const { unknown: figures } = take;
          this.doubted = take;
          this.sendBack(answer, [{ why: 'unknown', text: noSource(figures), figures }]);
          continue;
        }
        // The second answer is no better with such figures, or when it says it did something.
        if (this.doubted && (take.unknown.length || DONE.test(answer.say))) take = this.doubted;
        const { say } = take.answer;
        // Nothing of what waits for a click is there yet.
        const waits = take.resolved.changes.length > 0 && !take.problems.length;
        this.speak(waits && DONE.test(say) && IN_BOOK.test(say) ? '' : say);
        const { unknown } = take;
        if (unknown.length) this.note(() => pleaseCheck(unknown));
        const { changes: proposed } = take.resolved;
        if (proposed.length && !take.problems.length)
          return this.propose(take, proposed, { kind: 'question' });
        if (turnsDown && !proposed.length && this.isTurnedDown) {
          // The answer is there. What they don’t want goes, too.
          const back: BookChange = { id: 'c1', op: 0, kind: 'undo', requests: 1, steps: [] };
          take = { ...take, operations: [{ op: 'undo' }] };
          if (!this.options.automatic) return this.propose(take, [back], { kind: 'question' });
          this.operations = take.operations;
          await this.takeBackEarlier(1, { isAlone: false });
          break;
        }
        if (DONE.test(take.answer.say))
          this.note(() =>
            t(
              '这次只是回答，没有改动工作簿。',
              'This is only an answer: the workbook wasn’t changed.',
            ),
          );
        break;
      }
      // A correction can make things worse. The best answer so far is the one that counts.
      let take: Attempt = { answer, operations, resolved, problems };
      // Word for word the same again: asking once more brings nothing else.
      const stuck = answer.raw === this.returned;
      if (this.best && this.isWorse(take, this.best)) take = this.best;
      else if (
        problems.length &&
        !stuck &&
        (this.corrections < MOST_CORRECTIONS || problems.some(({ once }) => once))
      ) {
        this.best = take;
        this.corrections++;
        this.sendBack(answer, problems);
        continue;
      }
      if (await this.settle(take, signal)) return;
      const done = take.resolved.changes.length > 0;
      this.promises = done ? 0 : this.promises + 1;
      if (this.promises > MOST_PROMISES || !this.hasMore(done)) {
        this.more = undefined;
        break;
      }
    }
    if (this.more)
      this.note(() =>
        t(
          '这次先做到这里，还没有全部做完。说“继续”就接着做。',
          'That is as far as this goes at once, and not everything is done. Say “go on” to continue.',
        ),
      );
    this.set({ phase: 'done', progress: undefined });
  }

  /**
   * Whether an answer is worse than another: it would do harm, more of it can't be made, or nothing
   * is left of it.
   */
  private isWorse(one: Attempt, other: Attempt): boolean {
    const [harms, harmed] = [one, other].map((own) => {
      const asks = this.asksFirst(own);
      return asks !== undefined && HARMS.includes(asks.kind);
    });
    // To leave everything as it is does less harm, unless that is only what can't be made.
    const { resolved, problems } = harms ? other : one;
    if (harms !== harmed && (resolved.changes.length || !problems.length)) return harms;
    // What can't be made says at least why, and may be right the next time.
    if (!one.resolved.changes.length && !other.resolved.changes.length) return false;
    const [lacks, lacked] = [one, other].map((own) => this.lacking(own));
    if (lacks !== lacked) return lacks > lacked;
    const refused = (own: Attempt) => own.resolved.refused.length + own.resolved.beyond.length;
    if (refused(one) !== refused(other)) return refused(one) > refused(other);
    if (!one.resolved.changes.length && other.resolved.changes.length) return true;
    return one.problems.length > other.problems.length;
  }

  /** How much of what the request names an answer leaves out. */
  private lacking({ answer, operations, resolved: { changes } }: Attempt): number {
    return (
      this.stillThere(changes, answer.say).length +
      Number(this.lacksChart(changes, answer)) +
      Number(this.lacksSheet(changes, operations, answer))
    );
  }

  private resolve(
    operations: unknown[],
    read = this.read!,
    { shifts, keep }: { shifts?: Shift[]; keep?: Area[] } = {},
  ): Resolved {
    return resolveChanges(operations, read, {
      currency: currencyOf(read, this.options.words),
      can: this.abilities,
      only: this.only,
      ...(shifts && { shifts }),
      ...(keep && { keep }),
    });
  }

  /** What an answer changes, together with what is taken back before that. */
  private async workOut(
    given: unknown[],
    answer: GivenAnswer,
    turnsDown: boolean,
  ): Promise<{ operations: unknown[]; resolved: Resolved }> {
    this.lostCharts = [];
    const { broken } = answer;
    if (!broken.length && !turnsDown)
      for (const { operations, requests } of this.anew(given)) {
        const resolved = await this.afterUndo(operations, { requests, bare: true });
        if (resolved) return { operations, resolved };
      }
    const resolved = this.resolve(given);
    resolved.refused.push(...broken);
    const back = resolved.changes.find(isUndo);
    if (!back) return { operations: given, resolved };
    if (!undoesMore(this.options.words)) back.requests = 1;
    const isAlone = resolved.changes.length + resolved.refused.length === 1;
    const all =
      isAlone || turnsDown || broken.length
        ? undefined
        : ((await this.afterUndo(given, back)) ??
          (await this.afterUndo(given, { requests: back.requests, bare: true })));
    if (all) return { operations: given, resolved: all };
    // The rest is about cells as they are once that is taken back.
    if (!isAlone) answer.more ??= 'the rest of the request';
    if (turnsDown) answer.more ??= 'the question';
    return {
      operations: given,
      resolved: { ...resolved, changes: [back], refused: [], beyond: [] },
    };
  }
  /**
   * An answer that makes a sheet once more which a request before it made, such as a summary of only
   * some of the rows: the new one takes its place. What was changed since then is taken back first,
   * and made again on the new sheet, such as a chart of it. Where that can’t be done here, nothing
   * goes by itself: only the person or the model can tell what is to stay.
   */
  private anew(operations: unknown[]): { operations: unknown[]; requests: number }[] {
    const asked = operations.map(fieldsOf).filter(({ op }) => op !== 'undo');
    const made = asked.filter(isMaker).map(({ to, name }) => String(to ?? name ?? '').trim());
    const names = made.map((name) => name.toLowerCase());
    if (!made.length || this.state.rounds.length) return [];
    const before: Fields[] = [];
    let requests = 0;
    for (const turn of this.takeable) {
      const changes = turn.state.rounds
        .flatMap((round) => round.changes)
        .filter((one) => !isUndo(one));
      if (!changes.every((one) => names.includes(sheetOf(one)?.toLowerCase() ?? ''))) return [];
      before.unshift(...[...turn.carried].map((one) => fieldsOf(JSON.parse(one))));
      requests++;
      if (changes.some(madeBy)) break;
      if (requests === this.takeable.length) return [];
    }
    // A chart that is only changed is the one that was there.
    const given = asked.filter((one) => !changesChart(one));
    const others = before.filter(
      (one) => !isMaker(one) && one.op !== 'undo' && !given.some(({ op }) => op === one.op),
    );
    const again: Fields[] = [];
    for (const one of [...others, ...asked.filter(changesChart)]) {
      const next = onceMore(one, made);
      if (!next) return [];
      if (!changesChart(next)) {
        again.push(next);
        continue;
      }
      // Another kind or title for a chart, which has its name in Excel only once it is there.
      const charts = again.filter(({ op }) => op === 'chart');
      const own =
        charts.find(({ title }) => title === next.name) ??
        (charts.length === 1 ? charts[0] : undefined);
      if (!own) return [];
      again[again.indexOf(own)] = {
        ...own,
        type: next.type ?? own.type,
        title: next.title ?? own.title,
      };
    }
    if (!requests) return [];
    const all = [{ op: 'undo' }, ...given];
    // What a chart showed may be called otherwise now: 2025 is Revenue 2025 beside Cost 2025.
    const wide = again.map((one) => (one.op === 'chart' ? { ...one, values: 'all' } : one));
    return [
      ...(again.length ? [{ operations: [...all, ...again], requests }] : []),
      ...(again.some(({ op }) => op === 'chart')
        ? [{ operations: [...all, ...wide], requests }]
        : []),
      { operations: all, requests },
    ];
  }
  /**
   * The changes of an answer that takes something back first, worked out on the workbook as it will
   * be then. The cells are called what they are called now. Nothing when some of it can’t be made.
   */
  private async afterUndo(
    operations: unknown[],
    { requests, bare }: Pick<Undone, 'requests' | 'bare'>,
  ): Promise<Resolved | undefined> {
    const at = operations.findIndex((one) => fieldsOf(one).op === 'undo');
    const later = await this.without({ requests, bare }, this.read!);
    if (!later) return undefined;
    const rest = operations.map((one) => (fieldsOf(one).op === 'undo' ? undefined : one));
    const resolved = this.resolve(rest, later.read, { shifts: later.shifts });
    if (resolved.refused.length || !resolved.changes.length) return undefined;
    const back: BookChange = {
      ...{ id: `c${at + 1}`, op: at, kind: 'undo', requests, steps: [] },
      ...(bare && { bare }),
    };
    // A chart that doesn’t fit what is there now is missed.
    if (!operations.some((one) => fieldsOf(one).op === 'chart'))
      this.lostCharts = this.takeable
        .slice(0, requests)
        .flatMap(({ state }) => state.rounds.flatMap((round) => round.changes))
        .flatMap((one) => (one.kind === 'chart' ? [one.chart.title ?? one.sheet] : []));
    return { ...resolved, changes: [back, ...resolved.changes] };
  }
  /** The workbook as it would be without what the last requests changed. */
  private async without(
    { requests, bare }: Pick<Undone, 'requests' | 'bare'>,
    now: BookRead,
  ): Promise<Draft | undefined> {
    const draft = new Draft(now);
    const access = {
      overview: () => Promise.resolve(draft.read.info),
      run: (steps: BookStep[]) => Promise.resolve({ replies: draft.make(steps) }),
    };
    try {
      const all = this.takeable.map((turn) => ({ turn, isThere: true }));
      for (let left = requests; left > 0 && all.length; left--) {
        const { turn, isThere } = all.shift()!;
        if (isThere) await takeBack(access, now.info.id, turn.takingBack(draft.read).undo);
        if (bare) continue;
        const before = turn.tookBack.map((one) => ({ turn: one.turn, isThere: false }));
        // With more of them to go, what this one took back is the next, and isn’t there.
        if (left > 1) all.unshift(...before);
        else
          for (const { turn: one } of before.reverse())
            if (one.fits(draft.read))
              for (const round of one.state.rounds)
                one.onceMore(round, draft.read).forEach(({ steps }) => draft.make(steps));
      }
      return draft;
    } catch {
      return undefined;
    }
  }

  /** Answers what the model wants to see before it goes on. */
  private async lookFor(wanted: unknown[]) {
    this.set({ phase: 'looking' });
    this.looks++;
    // Seen again, wrong figures would be given once more in place of those it is shown now.
    if (this.doubted) this.extra = [];
    eachOf(wanted).forEach((one) => this.shown.add(askedFor(one)));
    await this.complete(sheetsNeeded(wanted, this.read!));
    const { only } = this;
    const looked = lookUp(only ? onlySeen(this.read!, only) : this.read!, wanted);
    this.looked = [this.looked, looked].filter(Boolean).join('\n\n');
    this.step({ kind: 'looked', count: wanted.length });
  }

  /** An answer goes back to the model with what is wrong with it. */
  private sendBack(answer: GivenAnswer, problems: Problem[]) {
    const why = [...new Set(problems.map((one) => one.why))];
    const figures = problems.flatMap((one) => one.figures ?? []);
    this.step({ kind: 'returned', why, ...(figures.length && { figures }) });
    this.returned = answer.raw;
    if (!ABOUT_FORM.test(answer.say)) this.said ||= answer.say;
    this.extra = [
      ...this.extra,
      ...correction(
        answer.raw,
        problems.map(({ text }) => text),
      ),
    ];
  }
  /** Whether the model hasn't been asked about something yet. */
  private firstTime(about: Why): boolean {
    const { size } = this.askedAbout;
    return this.askedAbout.add(about).size > size;
  }

  private async ask(
    signal: AbortSignal,
    about: Pick<Question, 'question' | 'turnsDown'>,
  ): Promise<GivenAnswer> {
    const { words, context, automatic, turns, request } = this.options;
    for (let misses = 0; ; misses++) {
      check(signal);
      this.set({ phase: 'thinking', progress: undefined });
      this.asked++;
      const messages = bookMessages({
        ...{ words, context, automatic, turns, ...about },
        only: this.only,
        read: this.read!,
        can: this.abilities,
        progress: this.progress,
        looked: this.looked,
      });
      const started = Date.now();
      let raw: string;
      try {
        raw = await request([...messages, ...this.extra], signal);
      } catch (error) {
        if (!(error instanceof ModelError) || error.cut === undefined || misses >= 2) throw error;
        this.extra = [
          ...this.extra,
          { role: 'assistant', content: '…' },
          { role: 'user', content: TOO_LONG },
        ];
        continue;
      }
      check(signal);
      const answer = readGiven(raw, { plainly });
      if (answer) {
        const { think } = answer;
        // Asked again, a model may think the same, or of the form it was told to keep.
        const again = this.thought && think.startsWith(this.thought.slice(0, 24));
        const text = this.extra.length && (again || ABOUT_FORM.test(think)) ? '' : think;
        this.thought ||= think;
        this.step({ kind: 'thought', text, seconds: secondsSince(started) });
        return answer;
      }
      this.step({ kind: 'misread' });
      if (misses >= 2)
        throw new Error(
          t(
            '模型的回答无法使用。请重试，或换一个模型。',
            'The model’s answer can’t be used. Try again, or choose another model.',
          ),
        );
      this.extra = [...this.extra, ...misread(raw)];
    }
  }

  /** What is wrong with changes before any of them is made. */
  private foreseen(
    resolved: Resolved,
    {
      answer,
      operations,
      question,
    }: { answer: GivenAnswer; operations: unknown[]; question: boolean },
  ): Problem[] {
    const { changes, refused, needless, beyond, before, after, shifts } = resolved;
    const { only } = this;
    const problems: Problem[] = refused.map((text) => ({
      ...{ why: 'cannot', text },
      about: [parseInt(text, 10) - 1],
    }));
    if (only && beyond.length)
      problems.push({
        why: 'beyond',
        text: `Only the selected cells may change (${only.map((area) => addressOf(area)).join(', ')}), but these go further: ${beyond.map(noted).join('; ')}. Leave them out.`,
      });
    if (changes.length === 1 && changes.some(isUndo)) return problems;
    const isDone = !changes.length && !problems.length && needless.length > 0;
    if (isDone && !this.more && this.firstTime('needless'))
      problems.push({
        ...{ once: true, why: 'needless' },
        text: `There is nothing to do: ${needless.join('; ')}. Say so, and leave changes empty.`,
      });
    const broken = brokenCells(before, after, shifts);
    if (broken.length) {
      const cause = (one: Broken) =>
        changes.filter(
          ({ at }) =>
            at?.sheet === one.at.sheet &&
            at.left <= one.at.left &&
            at.right >= one.at.left &&
            at.top <= one.at.top &&
            at.bottom >= one.at.top,
        );
      problems.push({
        why: 'errors',
        about: broken.flatMap((one) => cause(one).map(({ op }) => op)),
        text: `There would be errors in cells: ${broken.slice(0, 8).map(tellBroken).join('; ')}. Put the formulas right, with IF or IFERROR where a cell can be empty or 0.`,
      });
    }
    const { rounds } = this.state;
    if (
      !rounds.length &&
      claims(answer) &&
      !this.askedAbout.has('needless') &&
      this.firstTime('empty')
    )
      problems.push({
        once: true,
        why: 'empty',
        text: 'You say that something was done, but changes was empty. Give the operations, or say that nothing was changed.',
      });
    if (question) return problems;
    const idle = idleFormulas(changes, after);
    const aside = changes.flatMap((one) =>
      one.kind === 'highlight' && one.none ? [{ op: one.op, why: one.none }] : [],
    );
    if (idle.length + aside.length && this.firstTime('idle'))
      problems.push({
        ...{ once: true, why: 'idle', about: [...idle, ...aside].map(({ op }) => op) },
        text: [
          ...(idle.length
            ? [
                `This formula gives nothing in any row: ${idle.map(({ why }) => why).join('; ')}. Look whether it is about the right cells, such as the criterion it looks for. Keep it only if empty cells are right here, and say so.`,
              ]
            : []),
          ...aside.map(
            ({ why }) =>
              `The rule colors nothing: ${why}. Look whether it is about the right column. Call it by its name, such as Sales!Revenue. Keep it only if it is.`,
          ),
        ].join(' '),
      });
    const lost = this.lostFormulas(changes);
    if (lost.length && this.firstTime('values'))
      problems.push({
        ...{ once: true, why: 'values', about: lost.map(({ op }) => op) },
        text: `Values would be written over formulas: ${lost.map(({ area, lost: count }) => `${count} in ${addressOf(area)}`).join(', ')}. Give formulas there or leave those cells out, unless the person wants values instead of formulas.`,
      });
    if (this.lacksChart(changes, answer) && this.firstTime('chart'))
      problems.push({
        ...{ once: true, why: 'chart' },
        text: 'The request speaks of a chart, and no operation makes one. If one is wanted, add {"op":"chart","type":"column","data":"…","labels":"…","values":["…"],"title":"…"} to what you gave.',
      });
    const { lostCharts } = this;
    const wantsNone = NO_CHART.test(this.options.words);
    if (lostCharts.length && !answer.more && !wantsNone && this.firstTime('chart'))
      problems.push({
        ...{ once: true, why: 'chart' },
        text: `${lostCharts.map((title) => `The chart “${title}”`).join(' and ')} of the last request goes with what is taken back. Add one of what is made instead, unless it isn’t wanted any more.`,
      });
    const row = this.rowsForColumn(changes);
    if (row && this.firstTime('column')) {
      const { area, columns } = this.read!.blocks.get(row.at!.sheet)?.[0] ?? {};
      const own = { op: 'column', table: area && addressOf(area), name: '…', formula: '=…' };
      const first = JSON.stringify({ ...own, before: columns?.[0].name });
      problems.push({
        ...{ once: true, why: 'column', about: [row.op] },
        text: `The request asks for a new column, and no operation makes one. Instead of one there is this: ${noted(row)}. A column at the front is ${first}, and without before it goes to the end. Numbers for the rows are "=ROW()-1".`,
      });
    }
    const other = this.otherColumns(changes, operations, answer, before);
    if (other.length && this.firstTime('other'))
      problems.push({
        ...{ once: true, why: 'other', about: other.map(({ op }) => op) },
        text: other.map(({ text }) => text).join(' '),
      });
    const merged = this.mergedLabels(changes);
    if (merged.length && this.firstTime('labels'))
      problems.push({
        ...{ once: true, why: 'labels', about: merged.map(({ op }) => op) },
        text: `${merged
          .slice(0, 6)
          .map(
            ({ from, to, column, count }) =>
              `“${from}” and “${to}” are two different values of that column (${column}), and this turns ${count} of the first into the second.`,
          )
          .join(
            ' ',
          )} Only make those alike that mean the same: other spellings, spaces and short forms. What is another thing stays as it is.`,
      });
    const beside = shifts.length ? [] : this.besideSelection(changes);
    if (beside.length && this.firstTime('selection'))
      problems.push({
        ...{ once: true, why: 'selection', about: beside.map(({ op }) => op) },
        text: `${selectedAreas(this.read!)
          .map((area) => addressOf(area))
          .join(' and ')} is selected, and this is about other cells: ${beside
          .map((one) =>
            touched(one)
              .map((area) => addressOf(area))
              .join(', '),
          )
          .join(
            '; ',
          )}. A request that names no cells is about the selected ones, and only those. Keep the others only if it means them.`,
      });
    const rest = beside.length || shifts.length ? [] : this.leftOfSelection(changes);
    if (rest.length && this.firstTime('selection'))
      problems.push({
        ...{ once: true, why: 'selection' },
        text: `${rest.map((area) => addressOf(area)).join(' and ')} is selected as well, and nothing changes there. The request is about all of the selected cells, unless it names some of them.`,
      });
    if (this.lacksSheet(changes, operations, answer) && this.firstTime('sheet'))
      problems.push({
        ...{ once: true, why: 'sheet' },
        text: `The request wants something on a new sheet, and no operation makes one. Rows of a table are {"op":"copy","from":${JSON.stringify(this.read!.info.active)},"where":…,"to":"…"} there, sums and counts are summarize, and anything else is sheet. Give all operations again, with that one.`,
      });
    // It refers to nothing in its row, and isn't a number of it either.
    const single = changes.filter(
      (one) =>
        one.kind === 'column' &&
        one.formula !== undefined &&
        shifted(one.formula, 1, 0) === one.formula &&
        !/\b(?:ROWS?|RAND\w*)\s*\(/i.test(one.formula),
    );
    if (single.length && this.firstTime('single'))
      problems.push({
        ...{ once: true, why: 'single', about: single.map(({ op }) => op) },
        text: `${single
          .map(
            (one) =>
              one.kind === 'column' &&
              `“${one.name}” would say the same in every row: ${one.formula}.`,
          )
          .join(
            ' ',
          )} A single figure goes into one free cell, with its name in the cell before it: {"op":"set","range":"…","values":[["Total","=SUM([…])"]]}. Keep the column only if each row needs it.`,
      });
    const codes = changes.flatMap((one) =>
      one.kind === 'format' && one.look.number ? [{ op: one.op, code: one.look.number }] : [],
    );
    const [, sign] = CURRENCIES.find(([words]) => words.test(this.options.words)) ?? [];
    if (
      sign &&
      codes.length &&
      !codes.some(({ code }) => /[¥￥$€£]/.test(code)) &&
      this.firstTime('sign')
    )
      problems.push({
        ...{ once: true, why: 'sign', about: codes.map(({ op }) => op) },
        text: `The request asks for ${sign}, and ${codes[0].code} doesn’t show it. Write the sign into the code, such as "${sign}#,##0" or "${sign}#,##0.00".`,
      });
    const over = this.writtenOver(changes);
    if (over.length && this.firstTime('over')) {
      const places = over.map(({ area }) => {
        const own = before.grids.get(area.sheet)?.value(area.top, area.left);
        return `${addressOf(area)}${own === undefined || own === null ? '' : `, such as ${addressOf(cellAt(area.sheet, area.top, area.left), false)} “${String(own)}”`}`;
      });
      problems.push({
        ...{ once: true, why: 'over', about: over.map(({ op }) => op) },
        text: `The request only adds something, and this writes over what is there: ${places.join('; ')}. A new column is column, with before or after, new rows are append or insert, and anything else goes where the cells are free.`,
      });
    }
    const narrow = this.narrowed(changes, operations, before);
    if (narrow.length && this.firstTime('narrow'))
      problems.push({
        ...{ once: true, why: 'narrow', about: narrow.map(({ op }) => op) },
        text: narrow
          .map(
            ({ to, column, is }) =>
              `“${to}” only takes the rows where ${column} is ${is}, which leaves a single group, and nobody asked for that. Leave where out.`,
          )
          .join(' '),
      });
    const out = this.writtenOut(changes, operations);
    if (out.length && this.firstTime('copied'))
      problems.push({
        ...{ once: true, why: 'copied', about: out.map(({ op }) => op) },
        text: out
          .map(
            ({ name, from }) =>
              `“${name}” writes out numbers that are on ${from.join(' and ')}, and they won’t follow when those change. For sums or a comparison give summarize, with all of the tables in from; for rows copy; for single values formulas such as =${sheetPrefix(from[0])}B2. Keep the numbers only if they are to stay as they are.`,
          )
          .join(' '),
      });
    const left = this.stillThere(changes, answer.say);
    if (left.length && this.firstTime('left'))
      problems.push({ once: true, why: 'left', text: left.map(leftIn).join(' ') });
    const gone = this.unasked(changes, before);
    if (gone.length && this.firstTime('gone'))
      problems.push({
        ...{ once: true, why: 'gone', about: gone.map(({ op }) => op) },
        text: `Nobody asked to delete this: ${gone.map(noted).join('; ')}. Leave it in the workbook, unless the request means it.`,
      });
    const wrong = this.misstated(answer.say, operations, resolved);
    if (wrong.length && this.firstTime('claim')) {
      const cells = changes.flatMap(({ preview }) => preview?.cells ?? []).slice(0, 8);
      const then = cells.map(
        ({ at, was, now }) => `${at}: ${was === undefined ? '' : `${was} → `}${now}`,
      );
      problems.push({
        ...{ once: true, why: 'claim' },
        text: `You say ${wrong.join(', ')}, and no cell shows that after these changes${then.length ? `. They give ${then.join(', ')}` : ''}. Look whether they do what you say, and put right what is wrong: the operations or the words.`,
      });
    }
    const origin = problems.length ? this.originOf(operations) : undefined;
    if (origin) problems.push({ why: problems[0].why, text: origin, about: [] });
    const unknown = this.fromNowhere(changes);
    if (unknown.length && this.firstTime('unknown'))
      problems.push({
        ...{ once: true, why: 'unknown', figures: unknown },
        text: `These numbers are in no cell, file or message: ${unknown.slice(0, 20).join(', ')}. What can be worked out goes in as a formula, not as its result. What the person hasn’t given is left empty, and say so. Keep them only if they asked you for numbers of your own.`,
      });
    return problems;
  }

  /** Does what an answer says and tells the person, or proposes it, and then waits. */
  private async settle(take: Attempt, signal: AbortSignal): Promise<boolean> {
    const { answer, resolved } = take;
    const { changes, refused, beyond } = resolved;
    // How an answer was put right is nothing for the person: what it said before is.
    const say = (ABOUT_FORM.test(answer.say) && this.said) || answer.say;
    this.extra = [];
    this.thought = this.said = '';
    this.corrections = 0;
    this.best = undefined;
    // Nothing is done, whatever the answer says.
    const nothing = !changes.length && !this.state.rounds.length;
    const isDone = nothing && !refused.length && !beyond.length && this.askedAbout.has('needless');
    // What the person has to say first is no work that is left.
    const { more = '' } = answer;
    const asksPerson = (nothing && ASKS.test(answer.say)) || ASKS.test(more);
    // Nor is a remark on what was done.
    const isRemark = DONE.test(more) && !TO_DO.test(more);
    this.more = asksPerson || isRemark ? undefined : answer.more;
    const failed =
      nothing &&
      !this.more &&
      (refused.length > 0 ||
        beyond.length > 0 ||
        (!isDone && DONE.test(answer.say) && claims(answer)));
    // What is put right afterwards is seen in the thought process. The answer stays the answer.
    if (!this.repairing)
      this.speak(failed ? t('这次没有改动工作簿。', 'Nothing was changed in the workbook.') : say);
    const asks = this.asksFirst(take);
    this.tell(take, {
      nothing: nothing && !this.more && (failed || isDone || asksForChanges(answer)),
      claimed: !isDone && claims(answer),
      asked: asks?.kind === 'unknown',
      say: failed || this.repairing ? '' : say,
    });
    if (!changes.length) return false;
    this.operations = take.operations;
    this.count = changes.length;
    if (this.options.automatic && !asks) {
      try {
        await this.carryOut(changes, signal);
      } catch (error) {
        // What it says was done isn't.
        if (!this.state.rounds.length) this.set({ say: '' });
        throw error;
      }
      return false;
    }
    this.propose(take, changes, asks);
    return true;
  }
  /** Why changes wait for a click, whatever the mode is. */
  private asksFirst({
    resolved: { changes, before },
    operations,
  }: Pick<Attempt, 'resolved' | 'operations'>): Asks | undefined {
    const gone = this.unasked(changes, before);
    if (gone.length) return { kind: 'gone' };
    const names = changes.flatMap((one) =>
      one.kind === 'drop' ? [one.name] : one.kind === 'unchart' ? [one.called] : [],
    );
    if (names.length) return { kind: 'final', names };
    if (this.repairing) return undefined;
    const count = this.lostFormulas(changes).reduce((sum, { lost = 0 }) => sum + lost, 0);
    if (count) return { kind: 'values', count };
    const over = this.writtenOver(changes).reduce((sum, one) => sum + (one.over ?? 0), 0);
    if (over) return { kind: 'over', count: over };
    for (const one of changes) {
      const cells = one.kind === 'set' ? (one.over ?? 0) + (one.lost ?? 0) : 0;
      const wrong = cells && this.meantColumn(one, operations, this.options.words, before);
      if (wrong)
        return { kind: 'other', column: wrong.own.name, named: wrong.other.name, count: cells };
    }
    const [label, ...others] = this.mergedLabels(changes);
    if (label) {
      const { from, to, count: cells } = label;
      return { kind: 'labels', from, to, count: cells, others: others.length };
    }
    const figures = this.fromNowhere(changes);
    return figures.length && this.options.automatic ? { kind: 'unknown', figures } : undefined;
  }

  /** Changes wait for the person, and why they do. */
  private propose({ operations }: Attempt, changes: BookChange[], asks?: Asks) {
    this.operations = operations;
    this.count = changes.length;
    // “Yes, but in blue” is made of the same operations.
    const all = JSON.stringify(operations);
    this.offered = all.length > MOST_OFFERED ? changes.map(noted).join('; ') : all;
    this.set({ phase: 'waiting', asks, proposal: { changes } });
  }

  /** Tells the person what became of changes the model asked for, where it isn't as they read. */
  private tell(
    { operations, resolved }: Pick<Attempt, 'operations' | 'resolved'>,
    { nothing = false, claimed = false, asked = false, say = '' } = {},
  ) {
    const { changes, refused, beyond, after } = resolved;
    const notes: (() => string)[] = [];
    if (beyond.length)
      notes.push(() =>
        t(
          `只改选中的单元格，没有采用对其他内容的 ${beyond.length} 项改动。`,
          `Only the selected cells. ${beyond.length} change${beyond.length > 1 ? 's' : ''} to anything else ${beyond.length > 1 ? 'were' : 'was'} left out.`,
        ),
      );
    const n = refused.length;
    if (n)
      notes.push(() =>
        nothing
          ? t(
              '模型给出的改动做不到。换个说法再试一次，或者换一个模型。',
              'The model’s changes can’t be made. Put it another way, or try another model.',
            )
          : t(
              `有 ${n} 项改动做不到，已略过。`,
              `${n} change${n > 1 ? 's' : ''} couldn’t be made and ${n > 1 ? 'were' : 'was'} left out.`,
            ),
      );
    if (nothing && !n && !beyond.length)
      notes.push(() =>
        claimed
          ? t(
              '模型说做好了，却没有给出改动。再试一次，或者换一个模型。',
              'The model says it is done, but gave no changes. Try again, or try another model.',
            )
          : t(
              '已经是这样，没有需要改的地方。',
              'It is like that already: there was nothing to change.',
            ),
      );
    for (const { found } of changes) if (found) notes.push(...lookedUp(found));
    if (!nothing && DONE.test(say)) notes.push(...this.notDone(changes, after, say));
    const unclear = changes.flatMap((one) => (one.kind === 'clean' ? one.unclear : []));
    if (unclear.length)
      notes.push(() => {
        const some = unclear.slice(0, 5).map((area) => addressOf(area, false));
        const more = unclear.length - some.length;
        return t(
          `${some.join('、')}${more > 0 ? ` 等 ${unclear.length} 格` : ''} 的日期分不清日和月，保持原样。`,
          `The day and the month can’t be told apart in ${some.join(', ')}${more > 0 ? ` and ${more} more` : ''}, so ${unclear.length > 1 ? 'they stay' : 'it stays'} as ${unclear.length > 1 ? 'they are' : 'it is'}.`,
        );
      });
    const strange = changes.flatMap((one) =>
      one.kind === 'options' ? notListed(one.list, one.at!, after) : [],
    );
    if (strange.length)
      notes.push(() => {
        const some = strange.slice(0, 5).map((area) => addressOf(area, false));
        const more = strange.length - some.length;
        return t(
          `${some.join('、')}${more > 0 ? ` 等 ${strange.length} 格` : ''} 的内容不在选项里，保持原样。`,
          `${some.join(', ')}${more > 0 ? ` and ${more} more` : ''} ${strange.length > 1 ? 'have' : 'has'} something that isn’t in the list, and ${strange.length > 1 ? 'stay as they are' : 'stays as it is'}.`,
        );
      });
    const unknown = asked ? [] : this.fromNowhere(changes);
    // Figures that it says of the result once more, though they aren’t there. A small one may
    // count something that no cell tells.
    const odd = (
      this.askedAbout.has('claim') ? this.misstated(say, operations, resolved) : []
    ).filter((one) => !unknown.includes(one) && !/^\d{1,2}$/.test(one));
    if (unknown.length + odd.length) notes.push(() => pleaseCheck([...unknown, ...odd]));
    const idle = idleFormulas(changes, after).flatMap(({ op }) =>
      changes.flatMap((one) => (one.op === op && one.kind === 'column' ? [one.name] : [])),
    );
    if (idle.length)
      notes.push(() => {
        const names = idle.map((name) => `“${name}”`);
        return t(
          `${names.join('、')}现在每行都是空的，请看看公式对不对。`,
          `${names.join(' and ')} ${idle.length > 1 ? 'are' : 'is'} empty in every row for now. Check whether ${idle.length > 1 ? 'their formulas are' : 'its formula is'} right.`,
        );
      });
    const { sources } = this;
    const made = sources && this.mayInvent && hasExamples(changes, sources, this.read!);
    if (made && !EXAMPLES.test(this.state.say))
      notes.push(() =>
        t(
          '新工作表里的数字是示例，请换成你自己的。',
          'The numbers on the new sheet are examples. Replace them with your own.',
        ),
      );
    if (notes.length) this.note(...notes);
  }

  /** What an answer says is done, or was asked for, and isn't. */
  private notDone(changes: BookChange[], after: BookRead, say: string): (() => string)[] {
    const { blocks, info } = after;
    const claimsChart =
      !this.more &&
      say
        .split(/[。.!！?？;；\n]/)
        .some((part) => DONE.test(part) && CHART.test(part) && !NO_CHART.test(part));
    const hasChart = info.sheets.some(({ charts }) => charts.length > 0);
    const left = REPEATED.test(say)
      ? this.stillThere(changes, say).filter(({ what }) => what === 'repeated')
      : [];
    // Where they are by then.
    const rows = left.flatMap(({ area }) =>
      (blocks.get(area.sheet) ?? []).flatMap(({ duplicates }) => duplicates),
    );
    const some = rows.slice(0, 5);
    const more = rows.length - some.length;
    return [
      ...(rows.length
        ? [
            () =>
              t(
                `第 ${some.join('、')} 行${more ? `等 ${rows.length} 行` : ''}和别的行重复，还在表里。`,
                `${rows.length > 1 ? 'Rows' : 'Row'} ${some.join(some.length > 2 || more ? ', ' : ' and ')}${more ? ` and ${more} more` : ''} ${rows.length > 1 ? 'repeat others and are' : 'repeats another and is'} still there.`,
              ),
          ]
        : []),
      ...(claimsChart && !hasChart
        ? [
            () =>
              t(
                '还没有图表。说“画一张图”就可以补上。',
                'There is no chart yet. Say “add a chart” to get one.',
              ),
          ]
        : []),
    ];
  }

  /** Whether the request only asks something. */
  private get question(): boolean {
    return asksOfBook(this.options.words);
  }
  /** Whether all that the last request made is of the kind that this one doesn’t want. */
  private get isTurnedDown(): boolean {
    const { words } = this.options;
    const [last] = this.takeable;
    const kinds = last?.state.rounds.flatMap(({ changes }) => changes.map(({ kind }) => kind));
    return (
      !LEAVES.test(words) &&
      BY_NAME.some(
        ([named, some]) => named.test(words) && kinds?.every((kind) => some.includes(kind)),
      )
    );
  }
  /** Values that would take the place of formulas, though nobody asked for that. */
  private lostFormulas(changes: BookChange[]) {
    if (AS_VALUES.test(this.meant)) return [];
    return changes.flatMap((one) => (one.kind === 'set' && one.lost ? [one] : []));
  }
  /** What would be deleted though nobody asked for something to go. */
  private unasked(changes: BookChange[], read: BookRead): BookChange[] {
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
  private lacksChart(changes: BookChange[], { more }: GivenAnswer): boolean {
    const { words } = this.options;
    const all = [...changes, ...this.state.rounds.flatMap((round) => round.changes)];
    return (
      changes.length > 0 &&
      !more &&
      CHART.test(words) &&
      !NO_CHART.test(words) &&
      !all.some(({ kind }) => ['chart', 'rechart', 'unchart', 'undo'].includes(kind))
    );
  }
  /** Rows that are put in where a column was asked for. */
  private rowsForColumn(changes: BookChange[]): BookChange | undefined {
    const { words } = this.options;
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
  private otherColumns(
    changes: BookChange[],
    operations: unknown[],
    { say, think }: GivenAnswer,
    read: BookRead,
  ): { op: number; text: string }[] {
    const words = [this.options.words, think, say].join('\n');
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
  private meantColumn(one: BookChange, operations: unknown[], words: string, { blocks }: BookRead) {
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
    if (!block || !own?.name || speaksOf(words, own.name) || isMeant.test(this.options.words))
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
    const other = spoken(this.options.words) ?? spoken(words);
    return other && { area, own, other, body: block.body };
  }
  /**
   * How a summary of an earlier request is had otherwise, for an answer that changes it by hand:
   * the operation it came from, to be given once more.
   */
  private originOf(operations: unknown[]): string | undefined {
    const { active } = this.read!.info;
    const about = operations.map(fieldsOf).flatMap(({ op, range, table, sheet, where }) => {
      const changes = ['set', 'delete', 'compute', 'column', 'clean'].includes(String(op));
      if (!changes && !(op === 'view' && where)) return [];
      const named = String(sheet ?? table ?? range ?? '');
      return [(parseArea(named, active)?.sheet ?? (named || active)).toLowerCase()];
    });
    const made = this.takeable
      .flatMap((turn) => [...turn.carried])
      .find((one) => {
        const { op, to } = fieldsOf(JSON.parse(one));
        return (
          ['summarize', 'copy'].includes(String(op)) && about.includes(String(to).toLowerCase())
        );
      });
    return (
      made &&
      `“${String(fieldsOf(JSON.parse(made)).to)}” was made by ${made}. When it is wanted otherwise, give that operation once more, changed as they want it, such as with "where" for only some of the rows. The new one takes the place of the old one, with its chart. Then nothing on it has to be deleted or written.`
    );
  }
  /** What is written over other contents, though the request only wants something added. */
  private writtenOver(changes: BookChange[]) {
    const { meant } = this;
    if (!ADDS.test(meant) || ALTERS.test(meant)) return [];
    return changes.flatMap((one) => (one.kind === 'set' && one.over ? [one] : []));
  }
  /** Labels that become others, where they are only to be alike and the request names neither. */
  private mergedLabels(changes: BookChange[]) {
    const { meant } = this;
    if (!ALIKE.test(meant)) return [];
    const last = this.options.turns.slice(-1).map(({ words }) => words);
    const words = [meant, ...last].join('\n');
    return changes
      .flatMap(({ op, merged = [] }) => merged.map((one) => ({ op, ...one })))
      .filter(({ from, to }) => !namesLabel(words, from) && !namesLabel(words, to))
      .sort((a, b) => b.count - a.count);
  }
  /** The selected cells that a request is about: several, and it names no others. */
  private get aboutSelection(): Area[] {
    const { words } = this.options;
    const { grids, blocks, info } = this.read!;
    if (this.only || this.state.rounds.length || PLACES.test(words)) return [];
    const areas = selectedAreas(this.read!).filter((area) => !grids.get(area.sheet)?.isFree(area));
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
  private leftOfSelection(changes: BookChange[]): Area[] {
    const cells = changes.flatMap((one) => (one.kind === 'compute' ? [one.area] : []));
    const { grids } = this.read!;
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
  private besideSelection(changes: BookChange[]): BookChange[] {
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
  private lacksSheet(changes: BookChange[], operations: unknown[], { more }: GivenAnswer): boolean {
    const { words } = this.options;
    const all = [...changes, ...this.state.rounds.flatMap((round) => round.changes)];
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
  private narrowed(changes: BookChange[], operations: unknown[], { blocks }: BookRead) {
    const { words, turns } = this.options;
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
  private writtenOut(
    changes: BookChange[],
    operations: unknown[],
  ): { op: number; name: string; from: string[] }[] {
    if (AS_VALUES.test(this.meant) || INVENTED.test(this.meant)) return [];
    const { grids } = this.read!;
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
  private stillThere(changes: BookChange[], say: string): LeftRows[] {
    const { blocks, info } = this.read!;
    const goes = (what: string, sheet: string) =>
      changes.some((one) => one.kind === 'delete' && one.what === what && one.sheet === sheet);
    const named = (words: RegExp) =>
      words.test(this.options.words) || (DONE.test(say) && words.test(say));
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
  private get sources(): string[] | undefined {
    const { words, turns, context } = this.options;
    // What the model reads in a picture can't be looked up here.
    if (context.includeImages && context.materials.some(({ image }) => image)) return undefined;
    return [
      words,
      ...turns.flatMap((turn) => [turn.words, turn.say]),
      ...partsOf(context.materials),
      ...(this.looked ? [this.looked] : []),
    ];
  }
  /** Numbers in new cells that nothing the model was shown accounts for. */
  private fromNowhere(changes: BookChange[]): string[] {
    const { sources } = this;
    return sources
      ? unheardNumbers(changes, sources, this.read!, { examples: this.mayInvent })
      : [];
  }
  /** Whether a new sheet may have example numbers: a plan, a template, or nothing to go by. */
  private get mayInvent(): boolean {
    return INVENTED.test(this.meant) || numbersIn(this.first ?? this.read!).size === 0;
  }
  /** The same in an answer to a question. */
  private unfounded(say: string, read = this.read!): string[] {
    const { sources } = this;
    if (!sources || !say) return [];
    return unfounded(say, [...sources, bookListing(read)], read);
  }
  /** Figures that an answer gives for what its changes bring about, and that they don't. */
  private misstated(
    say: string,
    operations: unknown[],
    { changes, before, after }: Resolved,
  ): string[] {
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
  private get meant(): string {
    const { words, turns } = this.options;
    const last = turns[turns.length - 1];
    return YES.test(words) && last ? `${words}\n${last.words}\n${last.say}` : words;
  }

  /** Whether to ask again. */
  private hasMore(changed: boolean): boolean {
    const issues = changed ? this.state.issues : [];
    this.problems = issues.map(tellBroken);
    const repair = this.problems.length > 0 && this.repairs < MOST_REPAIRS;
    this.repairing = repair && !this.more;
    if (this.repairing) this.repairs++;
    return Boolean(this.more) || repair;
  }
  /** What has become of the request so far, once there is something to say. */
  private get progress(): Progress | undefined {
    const done = [
      ...this.state.rounds.flatMap(({ changes }) => changes.map(noted)),
      ...this.leftOut.map(leftOut),
    ];
    const { more: next, problems } = this;
    return done.length || next || problems.length ? { done, next, problems } : undefined;
  }

  /** What this Excel can do, and whether there is something to take back. */
  private get abilities(): BookAbilities {
    // One request takes back one other, unless it says more: a model may go on and on.
    const isDone = this.tookBack.length > 0 && !undoesMore(this.options.words);
    return { undo: this.takeable.length > 0 && !isDone };
  }
  /** Earlier requests whose changes are still there, the latest first. */
  private get takeable(): BookTurn[] {
    return [...(this.options.earlier ?? [])].reverse().filter((turn) => turn.canUndo);
  }
  /** Whether what this request changed is still there and can be taken back. */
  get canUndo(): boolean {
    const { rounds, undone } = this.state;
    return !undone && rounds.some(({ undo }) => undo.length > 0);
  }
  private async takeBackEarlier(requests: number, { isAlone = true, bare = false } = {}) {
    this.set({ phase: 'changing', progress: undefined });
    const turns: BookTurn[] = [];
    while (turns.length < requests) {
      const [turn] = this.takeable;
      if (!turn) break;
      // What it had taken the place of comes again, and may be the next one to go.
      await turn.undo(bare);
      turns.push(turn);
      this.tookBack.push({ turn, bare });
    }
    // What comes after it is held against the workbook as it is now.
    this.read = this.first = await this.look();
    this.shifts = [];
    const { length } = turns;
    // Given once more, it doesn’t take back what was before that.
    for (const one of this.operations)
      if (fieldsOf(one).op === 'undo') this.carried.add(JSON.stringify(one));
    const change: BookChange = {
      ...{ id: 'u1', op: 0, kind: 'undo', requests: length, steps: [] },
      ...(bare && { bare }),
    };
    this.set({
      phase: 'checking',
      rounds: [...this.state.rounds, { changes: [change], undo: [] }],
    });
    this.step({ kind: 'undone', requests: length });
    const all = turns.map(({ state }) => state.undone ?? { left: 0, stays: [] });
    const left = all.reduce((sum, one) => sum + one.left, 0);
    const stays = all.flatMap((one) => one.stays);
    const lost = all.some((one) => one.lost);
    // The model hasn't seen what came back, and it may say anything of it.
    if (!this.more && isAlone)
      this.set({
        say:
          left || stays.length || lost
            ? ''
            : t('工作簿和那之前一样。', 'The workbook is as it was before that.'),
      });
    if (left || stays.length || lost) this.note(() => whatStays({ left, stays, lost }));
  }

  /** Makes changes on the workbook as it is now, and looks at the result. */
  private async carryOut(chosen: BookChange[], signal: AbortSignal) {
    const back = chosen.find(isUndo);
    if (back && chosen.length === 1)
      return this.takeBackEarlier(back.requests, { isAlone: !this.question });
    // The person may have gone on working while the model thought.
    let read = await this.look();
    check(signal);
    let since = drift(this.read!, read);
    if (!since) throw new Error(tooDifferent());
    /** What moved before there was a look at the workbook that the result is held against. */
    let earlier = 0;
    if (back) {
      const { shifts: moved = [] } = (await this.without(back, read)) ?? {};
      // Stopped after this, nothing takes its place, and it comes again below.
      await this.takeBackEarlier(back.requests, { isAlone: false, bare: back.bare });
      read = this.read!;
      since = { shifts: [...since.shifts, ...moved], edited: since.edited };
      earlier = since.shifts.length;
    }
    const changes = chosen.filter((one) => one !== back);
    this.set({ phase: 'changing', progress: { done: 0, all: changes.length } });
    const { access } = this.options;
    const { info } = this.read!;
    const wanted = operationsIn(changes);
    const only = (some: Set<number>) =>
      this.operations.map((one, i) => (some.has(i) ? one : undefined));
    let { shifts } = since;
    const same = !back && !shifts.length && !since.edited.length;
    // Nothing of it was left out.
    const all = chosen.length === this.count;
    /** Operations worked out once more. What some of them need may be left out, or gone by now. */
    const again = (some: Set<number>, moved: { shifts: Shift[]; keep?: Area[] }) => {
      const { changes: now, refused } = this.resolve(only(some), read, moved);
      const lost = refused.map((text) => parseInt(text, 10) - 1);
      this.note(
        ...changes
          .filter(({ op }) => lost.includes(op))
          .map((one) => () => notMade(changeText(one), all ? isGone() : isLeftOut())),
      );
      return now;
    };
    let next = same && all ? changes : again(wanted, { shifts, keep: since.edited });
    const made: BookChange[] = [];
    const undo: Back[] = [];
    let stopped = false;
    const missed: NonNullable<Applied['refused']>[] = [];
    // What was taken back stands with what is made instead.
    const { rounds: before } = this.state;
    const rounds = back ? before.slice(0, -1) : before;
    const taken = back ? before.slice(-1).flatMap((round) => round.changes) : [];
    this.base ??= read;
    this.behind = true;
    for (;;) {
      const before = made.length;
      const applied = await applyChanges(access, next, read, {
        signal,
        progress: (done) => this.set({ progress: { done: before + done, all: changes.length } }),
      });
      const { refused } = applied;
      made.push(...applied.done, ...(refused?.halfway ? [refused.change] : []));
      undo.unshift(...applied.undo);
      shifts = [...shifts, ...applied.shifts];
      stopped = Boolean(applied.stopped);
      // It is known and can be taken back, whatever comes next.
      const ids = operationsIn(made);
      this.operations.forEach((one, i) => {
        if (ids.has(i)) this.carried.add(JSON.stringify(one));
      });
      const from = {
        operations: this.operations.map((one, i) => (ids.has(i) ? one : undefined)),
        shifts: since.shifts,
      };
      if (made.length)
        this.set({ rounds: [...rounds, { changes: [...taken, ...made], undo: [...undo], from }] });
      if (!refused) break;
      missed.push(refused);
      if (!applied.left.length) break;
      // Those after it, where their cells are now.
      read = await this.look();
      next = again(operationsIn(applied.left), { shifts });
    }
    if (missed.length)
      this.note(
        ...missed.map(
          ({ change, why, halfway }) =>
            () =>
              notMade(changeText(change), why, halfway),
        ),
      );
    if (back && !made.length) {
      // Nothing came in its place: what was there comes again.
      this.set({ rounds });
      await this.putBack();
      this.tookBack = [];
    }
    this.read = await this.look();
    this.behind = false;
    // What was looked up may be different by now.
    this.shown.clear();
    this.shifts = [...this.shifts, ...shifts.slice(earlier)];
    if (made.length) this.set({ phase: 'checking', progress: undefined });
    const kept = made.reduce((sum, one) => sum + ((one.kind === 'set' && one.kept) || 0), 0);
    if (kept)
      this.note(() =>
        t(
          `有 ${kept} 格你刚才改过，保持你写的内容。`,
          `${kept === 1 ? '1 cell' : `${kept} cells`} you changed in the meantime ${kept === 1 ? 'stays' : 'stay'} as you left ${kept === 1 ? 'it' : 'them'}.`,
        ),
      );
    const issues = brokenCells(this.first!, this.read, this.shifts);
    this.set({ issues });
    if (made.length) this.step({ kind: 'made', changes: made.length, issues: issues.length });
    // A new sheet is what the person wants to see next.
    const [sheet] = made.flatMap((one) =>
      one.kind === 'sheet' ? [one.name] : one.kind === 'summary' && one.onNew ? [one.onNew] : [],
    );
    if (sheet) await access.run([{ do: 'select', sheet, range: 'A1' }], info.id);
    if (stopped) check(signal);
    if (!made.length && missed.length) throw new Error(notMade('', missed[0].why));
  }

  /** Notes which changes of a proposal aren't ticked. */
  leave(left: string[]) {
    const { proposal } = this.state;
    if (proposal) this.set({ proposal: { ...proposal, left } });
  }
  /** Those that are. */
  get chosen(): string[] {
    const { changes = [], left } = this.state.proposal ?? {};
    return changes.map(({ id }) => id).filter((id) => !left?.includes(id));
  }

  /** Applies what the person chose of a proposal, and goes on with what is left. */
  async apply(ids: string[], signal: AbortSignal): Promise<void> {
    const { proposal } = this.state;
    if (!proposal) return;
    const chosen = proposal.changes.filter(({ id }) => ids.includes(id));
    if (!chosen.length) return this.discard();
    this.leftOut.push(
      ...proposal.changes.filter((one) => !chosen.includes(one)).map((one) => noted(one)),
    );
    const { length } = this.state.rounds;
    try {
      await this.carryOut(chosen, signal);
    } finally {
      // When nothing could be done, the proposal stays there to be applied again.
      if (this.state.rounds.length > length) this.settled();
    }
    if (this.hasMore(true)) await this.goOn(signal);
    else this.set({ phase: 'done' });
  }

  /** Makes what is still to come without asking. */
  dontAsk() {
    this.options.automatic = true;
  }
  /** Nothing waits for the person any more. */
  private settled(next?: Partial<TurnState>) {
    this.offered = undefined;
    this.set({ proposal: undefined, asks: undefined, ...next });
  }
  /** Lets a proposal go. A later request may come back to it. */
  discard() {
    const { offered } = this;
    this.settled({ phase: 'done', discarded: true });
    this.offered = offered;
  }

  /** What there is to take back in the workbook as it is now. */
  private takingBack(now: BookRead): { undo: Back[]; left: number } {
    const undo = [...this.state.rounds].reverse().flatMap((round) => round.undo);
    // Rows may have come and gone since.
    const since = this.behind ? undefined : drift(this.read!, now);
    return followed(undo, since?.shifts ?? []);
  }
  /** Whether all is as it was before the first change, so that they can be made once more. */
  private fits(now: BookRead): boolean {
    const since = this.base && drift(this.base, now);
    return since !== undefined && !since.shifts.length && !since.edited.length;
  }
  /**
   * The changes of a round, worked out once more from its operations: a chart that is made again
   * has another name in Excel.
   */
  private onceMore({ from }: Round, read: BookRead): BookChange[] {
    return from ? this.resolve(from.operations, read, { shifts: from.shifts }).changes : [];
  }
  /** Makes again what this request took back, the earliest first. It says whether all of it came. */
  private async putBack(): Promise<boolean> {
    let whole = true;
    for (const { turn } of [...this.tookBack].reverse()) whole = (await turn.makeAgain()) && whole;
    return whole;
  }
  /** Makes the changes again that a later request took back. */
  private async makeAgain(): Promise<boolean> {
    // They took the place of something themselves, which may be there again.
    for (const { turn, bare } of this.tookBack) if (turn.canUndo) await turn.undo(bare);
    let read = await this.look();
    if (!this.fits(read)) return false;
    const rounds: Round[] = [];
    let whole = true;
    for (const round of this.state.rounds) {
      const own = this.onceMore(round, read);
      if (!own.length) {
        rounds.push(round);
        whole &&= round.changes.every(isUndo);
        continue;
      }
      const { done, undo } = await applyChanges(this.options.access, own, read);
      const changes = [...round.changes.filter(isUndo), ...done];
      rounds.push({ ...round, changes, undo });
      whole &&= changes.length === round.changes.length;
      read = await this.look();
    }
    this.read = read;
    this.back = undefined;
    this.set({ rounds, undone: undefined });
    return whole;
  }
  /**
   * Takes back all that this request changed. What it took back itself comes again, but not with
   * `bare`: then something else takes its place.
   */
  async undo(bare = false): Promise<void> {
    const { access } = this.options;
    const { id } = this.read!.info;
    this.back ??= { ...this.takingBack(await this.look()), stays: [] };
    const { back } = this;
    const { left, stays } = await takeBack(access, id, back.undo);
    back.left += left;
    back.stays.push(...stays);
    const lost = !bare && !(await this.putBack());
    // What was still proposed was about the workbook with those changes.
    this.settled({
      phase: 'done',
      undone: {
        ...{ left: back.left, stays: back.stays },
        ...(lost && { lost }),
        ...(bare && { replaced: true }),
      },
    });
  }

  /** The cells that words of the answer name. */
  cellsIn(words: string): NamedCells[] {
    return this.read ? namedCells(words, this.read.info) : [];
  }
  /** Shows the cells of a change. */
  async show(area: Area): Promise<void> {
    const { failed } = await this.options.access.run(
      [{ do: 'select', sheet: area.sheet, range: addressOf(area, false) }],
      this.read!.info.id,
    );
    if (failed) throw new Error(uiMessage(failed));
  }

  /** This request as later ones know it. */
  past(): PastTurn {
    const { say, rounds, undone, phase } = this.state;
    const changes = rounds.flatMap((round) => round.changes);
    const places = [...new Set(changes.map(placeOf).filter(Boolean))];
    return {
      words: this.options.words,
      say,
      done: [...changes.map(noted), ...this.leftOut.map(leftOut)],
      ...(this.offered && { proposed: this.offered }),
      ...(!undone && places.length && { places }),
      ...(this.more && !undone && { left: this.more }),
      ...(phase !== 'done' && phase !== 'waiting' && { stopped: true }),
      ...(undone && { undone: true }),
    };
  }
}

/** Rows that were to go and are still there. */
interface LeftRows {
  what: 'repeated' | 'empty';
  area: Area;
  rows: number[];
}
/** The same for the model, with what takes them out. */
function leftIn({ what, area, rows }: LeftRows): string {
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
/** Figures without a source, for the model and for the person. */
const noSource = (figures: string[]) =>
  `These figures are in no cell, file or message: ${figures.join(', ')}. Don’t work figures out in your head: ask for them in read, such as {"from":"Sales","by":"Region","show":"sum Revenue"}, and answer once you have them. Or leave them out.`;
/** What a look-up in another table left open, for the person. */
function lookedUp({ from, missing, several, none }: Found): (() => string)[] {
  const named = (names: string[]) => {
    const [some, more] = [names.slice(0, 3), names.length - 3];
    return t(
      `“${some.join('”“')}”${more > 0 ? `等 ${names.length} 项` : ''}`,
      `${some.map((name) => `“${name}”`).join(', ')}${more > 0 ? ` and ${more} more` : ''}`,
    );
  };
  const [one, own] = [missing.length === 1, several.length === 1];
  return [
    ...(missing.length
      ? [
          () =>
            t(
              `“${from}”里没有${named(missing)}，那几行${none ? `显示“${none}”` : '是空的'}。`,
              `${named(missing)} ${one ? 'isn’t' : 'aren’t'} in “${from}”, so ${none ? `${one ? 'its' : 'their'} rows show “${none}”` : `there is nothing in ${one ? 'its' : 'their'} rows`}.`,
            ),
        ]
      : []),
    ...(several.length
      ? [
          () =>
            t(
              `${named(several)}在“${from}”里不止一行，内容不同，取的是第一行。`,
              `${named(several)} ${own ? 'has' : 'have'} several rows in “${from}” that differ. The first one is taken.`,
            ),
        ]
      : []),
  ];
}
function pleaseCheck(figures: string[]): string {
  const [some, more] = [figures.slice(0, 5).join(t('、', ', ')), figures.length - 5];
  return t(
    `请核对：${some}${more > 0 ? ` 等 ${figures.length} 个数字` : ''} 在工作簿、资料和对话里都找不到。`,
    `Please check: ${some}${more > 0 ? ` and ${more} more` : ''} ${figures.length > 1 ? 'are' : 'is'} in none of the cells, files and messages.`,
  );
}
/** What wasn't taken back. */
export function whatStays({ left, stays, lost }: NonNullable<TurnState['undone']>): string {
  const cells = left
    ? t(
        `有 ${left} 格后来改过，保持原样。`,
        `${left === 1 ? '1 cell was' : `${left} cells were`} changed since and stay${left === 1 ? 's' : ''}.`,
      )
    : '';
  const lines = stays.length
    ? t(
        `${stays.join('、')} 里有后来写的内容，所以保留。`,
        `${stays.join(', ')} ${stays.length > 1 ? 'have' : 'has'} something in it that was written since, and stay${stays.length > 1 ? '' : 's'}.`,
      )
    : '';
  const before = lost
    ? t(
        '再之前的那次改动没有恢复，因为工作簿后来变过。',
        'What was there before that couldn’t be made again, because the workbook was changed since.',
      )
    : '';
  return [cells, lines, before].filter(Boolean).join(t('', ' '));
}
const notMade = (place: string, reason: string, halfway = false): string => {
  const why = uiMessage(reason);
  if (!place) return why || t('Excel 没有接受这些改动。', 'Excel didn’t accept these changes.');
  const text = halfway
    ? t(`只改了一部分：${place}。${why}`, `Done only in part: ${place}. ${why}`)
    : t(`没有改成：${place}。${why}`, `Not done: ${place}. ${why}`);
  return text.trim();
};
const isLeftOut = () => t('它需要没有勾选的改动。', 'It needs a change that you left out.');
const isGone = () => t('它需要的内容不在。', 'What it needs isn’t there.');
const otherBook = () =>
  t(
    '当前是另一个工作簿，没有改动。请回到原来的工作簿再试。',
    'Another workbook is in front, so nothing was changed. Go back to the first one and try again.',
  );
const tooDifferent = () =>
  t(
    '工作簿在这期间变化较大，没有改动。请重新发送。',
    'The workbook has changed a lot in the meantime, so nothing was changed. Send it again.',
  );
