import type { Cell } from './types';

// Names of months, quarters and days of the week, which come in an order of their own.

const MONTHS =
  'january february march april may june july august september october november december'.split(
    ' ',
  );
const DAYS = 'monday tuesday wednesday thursday friday saturday sunday'.split(' ');
const DIGITS = '一二三四五六七八九十';

/** Which name a word is or is short for, counted from 1: Sep and Sept are September. */
const placeOf = (names: string[], word: string) =>
  word.length < 3 ? 0 : names.findIndex((name) => name.startsWith(word)) + 1;
/** 3, 三 or 十二 as a number. */
function numberOf(text: string): number {
  if (/^\d+$/.test(text)) return Number(text);
  const [tens, ones] = text.length > 1 ? ['十', text.slice(1)] : ['', text];
  return (tens ? 10 : 0) + DIGITS.indexOf(ones) + 1;
}

/** Where a name such as Mar, 3月, 2026年3月, Q2, 第二季度 or 周三 stands, and among which others. */
export function placeInTime(value: Cell): { of: string; at: number } | undefined {
  if (typeof value !== 'string') return undefined;
  const text = value.normalize('NFKC').trim().toLowerCase();
  const inYear = (of: string, year: string | undefined, at: number, most: number) =>
    at >= 1 && at <= most
      ? { of: `${of}${year ? ' of a year' : ''}`, at: Number(year ?? 0) * 100 + at }
      : undefined;

  const [, word, after] = /^([a-z]{3,9})\.?(?:[\s,-]+(\d{4}))?$/.exec(text) ?? [];
  if (word) {
    const month = placeOf(MONTHS, word);
    return month
      ? inYear('months', after, month, 12)
      : after
        ? undefined
        : inYear('days', after, placeOf(DAYS, word), 7);
  }
  const [, year, month] =
    /^(?:(\d{4})\s*年\s*)?(\d{1,2}|十[一二]?|[一二三四五六七八九])\s*月份?$/.exec(text) ?? [];
  if (month) return inYear('months', year, numberOf(month), 12);
  const [, before, quarter, later] =
    /^(?:(\d{4})[\s-]*)?q([1-4])(?:[\s-]*(\d{4}))?$/.exec(text) ?? [];
  if (quarter) return inYear('quarters', before ?? later, Number(quarter), 4);
  const [, own, part] = /^(?:(\d{4})\s*年\s*)?第?([1-4一二三四])\s*季度?$/.exec(text) ?? [];
  if (part) return inYear('quarters', own, numberOf(part), 4);
  const [, day] = /^(?:周|星期|礼拜)([一二三四五六日天])$/.exec(text) ?? [];
  return day ? { of: 'days', at: '一二三四五六日天'.indexOf(day) + 1 } : undefined;
}
