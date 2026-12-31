// Finds all amounts, dates and the like in a text: “put all amounts in bold”.
import type { Edit } from './types';

export type Every = 'amount' | 'date' | 'percentage' | 'number';
type Place = Pick<Edit, 'from' | 'to'>;

const DIGITS = '(?:\\d{1,3}(?:,\\d{3})+(?:\\.\\d+)?|\\d+(?:[.,]\\d+)?)';
const HAN = '[〇零一二两三四五六七八九十百千万亿]';
const SIGN = '(?:(?:US|HK|A|C)?\\$|[€£¥￥])';
const CODE = '(?:EUR|USD|GBP|CHF|CNY|RMB|JPY|HKD)';
const UNIT = `(?:euros?|dollars?|pounds?|francs?|yuan|yen|${CODE})(?![A-Za-z])|[€£]|(?:美|欧|日|港)?元|英镑|人民币|块钱`;
const SCALE = '(?:(?:thousand|million|billion|mn|bn|[km])(?![A-Za-z])|[百千万亿]+)';
const MONTH =
  '(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sept?(?:ember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)';
const DAY = '\\d{1,2}(?:st|nd|rd|th)?';
const YEAR = '(?:19|20)\\d{2}';

/** The first of several that fits counts. What comes before a number may not belong to it. */
const PATTERNS: Record<Every, string[]> = {
  amount: [
    `(?:${SIGN}|${CODE} )\\s?${DIGITS}(?:\\s?${SCALE})?`,
    `${DIGITS}\\s?(?:${SCALE}\\s?)?(?:${UNIT})`,
    `[〇零一二两三四五六七八九十]${HAN}{0,11}(?:(?:美|欧|日|港)?元|英镑|块钱)`,
  ],
  date: [
    `${YEAR}\\s?年(?:\\s?\\d{1,2}\\s?月(?:\\s?\\d{1,2}\\s?[日号])?)?`,
    '\\d{1,2}\\s?月\\s?\\d{1,2}\\s?[日号]',
    '[一二三四五六七八九十]{1,3}月[一二三四五六七八九十]{1,3}[日号]',
    `${DAY} ${MONTH}\\b(?:,? ${YEAR})?`,
    `${MONTH} ${DAY}\\b(?:,? ${YEAR})?`,
    `${YEAR}[-/]\\d{1,2}[-/]\\d{1,2}`,
    `\\d{1,2}[./]\\d{1,2}[./]${YEAR}`,
  ],
  percentage: [`${DIGITS}\\s?(?:[%％‰]|percent\\b|per cent\\b)`, `百分之${HAN}{1,6}`],
  number: [`${DIGITS}[%％‰]?(?![A-Za-z])`],
};
export function everyIn(text: string, kind: Every): Place[] {
  const own = new RegExp(`(^|[^A-Za-z\\d.,])(${PATTERNS[kind].join('|')})`, 'gi');
  const places: Place[] = [];
  for (let found = own.exec(text); found; found = own.exec(text)) {
    const from = found.index + found[1].length;
    places.push({ from, to: from + found[2].length });
    // The sign before the next one may be the last of this one.
    own.lastIndex = from + found[2].length;
  }
  return places;
}
const NAMES: [RegExp, Every][] = [
  [/amount|money|price|currenc|金额|价格|款/i, 'amount'],
  [/date|deadline|day|日期|时间/i, 'date'],
  [/percent|share|百分|比例/i, 'percentage'],
  [/number|figure|digit|数字|数据|数值/i, 'number'],
];
/** What a model calls them. */
export const everyNamed = (name: string): Every | undefined =>
  NAMES.find(([names]) => names.test(name))?.[1];

/** A heading that says in which money the figures under it are: Revenue (EUR), 收入（万元）. */
export const isOfMoney = (heading: string): boolean =>
  new RegExp(`[（(,，/]\\s*(?:in |单位[:：]\\s*)?(?:${SCALE}\\s?)?(?:${UNIT}|\\$|¥|￥)`, 'i').test(
    heading,
  );

/** A pattern as models write it, if it is one and can't take forever. */
export function patternIn(text: string): RegExp | undefined {
  const isPattern = /\\[dwsbDWS]|\[[^\]]+\][+*?{]|\.[+*]/.test(text);
  // Repetitions within repetitions.
  if (!isPattern || text.length > 200 || /[+*}][^()]*\)[+*{]/.test(text)) return undefined;
  try {
    return new RegExp(text.replace(/^\/(.*)\/[a-z]*$/, '$1'), 'g');
  } catch {
    return undefined;
  }
}
/** What a pattern finds. */
export function matchesIn(text: string, pattern: RegExp): Place[] {
  return [...text.matchAll(pattern)].flatMap(({ 0: own, index }) =>
    own.trim() ? [{ from: index, to: index + own.length }] : [],
  );
}
