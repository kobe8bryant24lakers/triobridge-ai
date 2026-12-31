// Numbers and dates as Excel keeps and shows them.

/** Days from Excel's day 0 to 1970, for every date after February 1900. */
const EPOCH = 25_569;
const DAY = 86_400_000;

/** The number of a date. Months and days beyond their end carry over. */
export function fromParts(year: number, month: number, day: number): number {
  return Math.round(Date.UTC(year, month - 1, day) / DAY) + EPOCH;
}
export function partsOf(value: number) {
  // Half a second more: times are kept as parts of a day, and never quite exact.
  const date = new Date(Math.round((value - EPOCH) * 86_400) * 1000);
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
    hour: date.getUTCHours(),
    minute: date.getUTCMinutes(),
    second: date.getUTCSeconds(),
    weekday: date.getUTCDay(),
  };
}
const two = (number: number) => String(number).padStart(2, '0');
/** A date as 2026-03-05, with its time where it has one. */
export function isoOf(value: number): string {
  const { year, month, day, hour, minute, second } = partsOf(value);
  const date = `${year}-${two(month)}-${two(day)}`;
  const time = `${two(hour)}:${two(minute)}${second ? `:${two(second)}` : ''}`;
  return hour || minute || second ? `${date} ${time}` : date;
}

/** A format code without the texts in it, colors, places and conditions. */
const bare = (code: string) =>
  code.replace(/"[^"]*"|\\.|[_*]./g, '').replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '');
export const isDateFormat = (code: string): boolean =>
  !/^general$/i.test(code) && /[ymdhs]/i.test(bare(code).split(';')[0].replace(/E[+-]/gi, ''));

const MONTHS =
  'January February March April May June July August September October November December'.split(
    ' ',
  );
const DAYS = 'Sunday Monday Tuesday Wednesday Thursday Friday Saturday'.split(' ');

function shownDate(value: number, code: string): string | undefined {
  const { year, month, day, hour, minute, second, weekday } = partsOf(value);
  const half = /AM\/PM|A\/P/i.test(code);
  const tokens = code.match(/"[^"]*"|\\.|\[[^\]]*\]|AM\/PM|A\/P|y+|m+|d+|h+|s+|./gi) ?? [];
  let before = '';
  let shown = '';
  for (const [i, token] of tokens.entries()) {
    const kind = token[0].toLowerCase();
    if (/^"/.test(token)) shown += token.slice(1, -1);
    else if (/^\\/.test(token)) shown += token.slice(1);
    else if (/^\[/.test(token)) {
      // A language, which only changes names.
      if (!/^\[\$/.test(token)) return undefined;
    } else if (/^(?:AM\/PM|A\/P)$/i.test(token)) shown += hour < 12 ? 'AM' : 'PM';
    else if (kind === 'y') shown += token.length > 2 ? year : two(year % 100);
    else if (kind === 'd')
      shown +=
        token.length === 1
          ? day
          : token.length === 2
            ? two(day)
            : token.length === 3
              ? DAYS[weekday].slice(0, 3)
              : DAYS[weekday];
    else if (kind === 'h') {
      const own = half ? hour % 12 || 12 : hour;
      shown += token.length > 1 ? two(own) : own;
    } else if (kind === 's') shown += token.length > 1 ? two(second) : second;
    else if (kind === 'm') {
      // Minutes stand after hours or before seconds.
      const next = tokens.slice(i + 1).find((one) => /^[ymdhs]/i.test(one));
      const minutes = before === 'h' || /^s/i.test(next ?? '');
      const own = minutes ? minute : month;
      shown +=
        token.length === 1
          ? own
          : token.length === 2
            ? two(own)
            : token.length === 3
              ? MONTHS[month - 1].slice(0, 3)
              : MONTHS[month - 1];
    } else shown += token;
    if (/^[ymdhs]/i.test(token)) before = kind;
  }
  return shown;
}

/** A number as a format shows it; undefined for a format that isn't followed here. */
export function shownAs(value: number, code: string): string | undefined {
  if (!code || /^general$/i.test(code)) return String(Number(value.toPrecision(11)));
  if (/^@/.test(code)) return String(value);
  if (isDateFormat(code)) return shownDate(value, code.split(';')[0]);
  const sections = code.match(/(?:"[^"]*"|\\.|[^;])+/g) ?? [];
  if (sections.some((one) => /\[[<>=]/.test(one))) return undefined;
  const at = value < 0 && sections.length > 1 ? 1 : value === 0 && sections.length > 2 ? 2 : 0;
  const section = sections[at] ?? '';
  const parts = section.match(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|[0#?][0#?,.]*|./g) ?? [];
  const digits = parts.filter((part) => /^[0#?]/.test(part));
  if (digits.length > 1 || /E[+-]/i.test(bare(section)) || digits[0]?.includes('?'))
    return undefined;
  const pattern = digits[0] ?? '';
  const percent = bare(section).includes('%') ? 100 : 1;
  const thousands = /,+$/.exec(pattern)?.[0].length ?? 0;
  const [whole, fraction = ''] = pattern.replace(/,+$/, '').split('.');
  const own = (Math.abs(value) * percent) / 1000 ** thousands;
  let [left, right = ''] = Number(own.toPrecision(15)).toFixed(fraction.length).split('.');
  // Rounded as Excel does it, half away from zero.
  if (fraction.length < 10) {
    const factor = 10 ** fraction.length;
    [left, right = ''] = (Math.round(Number((own * factor).toPrecision(15))) / factor)
      .toFixed(fraction.length)
      .split('.');
  }
  while (right && /#$/.test(fraction.slice(0, right.length)) && right.endsWith('0'))
    right = right.slice(0, -1);
  left = left.padStart(whole.replace(/[^0]/g, '').length, '0');
  if (!whole.includes('0') && left === '0' && whole) left = '';
  if (whole.includes(',')) left = left.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  const body = parts
    .map((part) =>
      /^[0#?]/.test(part)
        ? left + (right ? `.${right}` : '')
        : /^"/.test(part)
          ? part.slice(1, -1)
          : /^\\/.test(part)
            ? part.slice(1)
            : /^[_*]/.test(part)
              ? ''
              : /^\[\$/.test(part)
                ? part.slice(2, -1).split('-')[0]
                : /^\[/.test(part)
                  ? ''
                  : part,
    )
    .join('');
  return (value < 0 && at === 0 ? '-' : '') + body;
}

/** The sign of the currency that a format shows: $ in [$$-409]#,##0, and none in [$-F800]dddd. */
export const signOf = (code: string): string | undefined =>
  /[¥￥$€£₩₹]/.exec(code.replace(/\[\$([^\]-]*)[^\]]*\]/g, '$1'))?.[0];
// In a format, Excel says $ or "$" for the currency of the computer, whose sign is `own`, and takes
// them for it: dollars would be shown as yuan on one that is set to China.
const insteadOf$ = (code: string, own: string | undefined, sign: string): string =>
  !own || own === '$'
    ? code
    : code.replace(/"[^"]*"|\\.|\[[^\]]*\]|\$/g, (part) =>
        part === '$' || part === '"$"' ? sign : part,
      );
/** A format with a $ that stays one. */
export const asDollars = (code: string, own: string | undefined): string =>
  insteadOf$(code, own, '[$$-409]');
/** A format as Excel tells it, with the sign that is shown. */
export const withOwnSign = (code: string, own: string | undefined): string =>
  insteadOf$(code, own, `"${own}"`);

const CURRENCY = /[$€£¥￥₩₹]|元|人民币|\b(?:RMB|CNY|USD|EUR)\b/i;
/**
 * The number that a text says: 1,200, 12%, ¥30 or (45). Not one that only looks like it, such as a
 * phone number or 00123, which would lose something as a number.
 */
export function numberIn(
  text: string,
): { value: number; percent?: boolean; currency?: string } | undefined {
  const plain = text
    .replace(/[０-９．，％（）－]/g, (one) => String.fromCharCode(one.charCodeAt(0) - 0xfee0))
    .replace(/[\u00a0\u3000]/g, ' ')
    .trim();
  const currency = CURRENCY.exec(plain)?.[0];
  let words = (currency ? plain.replace(currency, '') : plain).trim();
  const minus = /^\(.*\)$/.test(words) || /^-/.test(words);
  words = words.replace(/^\((.*)\)$/, '$1').replace(/^[-+]\s*/, '');
  const percent = /%$/.test(words);
  words = words.replace(/\s*%$/, '');
  if (!/^(?:\d{1,3}(?:[, ]\d{3})+|\d+)?(?:\.\d+)?$/.test(words) || !/\d/.test(words))
    return undefined;
  const bareWords = words.replace(/[, ]/g, '');
  if (/^0\d/.test(bareWords)) return undefined;
  // Eleven digits and more in one go are a phone or an account.
  if (!percent && !currency && /^\d{11,}$/.test(words)) return undefined;
  const value = Number(bareWords) / (percent ? 100 : 1);
  return {
    value: Number((minus ? -value : value).toPrecision(15)),
    ...(percent && { percent }),
    ...(currency && { currency }),
  };
}

const monthNamed = (name: string) =>
  MONTHS.findIndex((month) => month.slice(0, 3).toLowerCase() === name.slice(0, 3).toLowerCase()) +
  1;
function dateOf(year: number, month: number, day: number): number | undefined {
  const full = year < 100 ? year + (year < 50 ? 2000 : 1900) : year;
  if (full < 1901 || full > 2200 || month < 1 || month > 12) return undefined;
  const value = fromParts(full, month, day);
  return partsOf(value).month === month && day > 0 ? value : undefined;
}
/** The date a text says, or both that it may mean: 3/5/2026 is in March or in May. */
export function dateIn(
  text: string,
): { value: number } | { dayFirst: number; monthFirst: number } | undefined {
  const words = text
    .replace(/[０-９]/g, (one) => String.fromCharCode(one.charCodeAt(0) - 0xfee0))
    .replace(/[\u00a0\u3000]/g, ' ')
    .trim();
  const is = (year: string, month: string | number, day: string) => {
    const value = dateOf(Number(year), Number(month), Number(day));
    return value === undefined ? undefined : { value };
  };
  let found = /^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$/.exec(words);
  if (found) return is(found[1], found[2], found[3]);
  found = /^((?:19|20)\d{2})(\d{2})(\d{2})$/.exec(words);
  if (found) return is(found[1], found[2], found[3]);
  found = /^(\d{1,2})(?:st|nd|rd|th)?[-\s.]*([A-Za-z]{3,9})\.?[-\s,.]*(\d{4}|\d{2})$/.exec(words);
  if (found && monthNamed(found[2])) return is(found[3], monthNamed(found[2]), found[1]);
  found = /^([A-Za-z]{3,9})\.?\s*(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/.exec(words);
  if (found && monthNamed(found[1])) return is(found[3], monthNamed(found[1]), found[2]);
  found = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})$/.exec(words);
  if (!found) return undefined;
  const [, one, other, year] = found;
  const dayFirst = dateOf(Number(year), Number(other), Number(one));
  const monthFirst = dateOf(Number(year), Number(one), Number(other));
  if (dayFirst === undefined || monthFirst === undefined || dayFirst === monthFirst) {
    const value = dayFirst ?? monthFirst;
    return value === undefined ? undefined : { value };
  }
  return { dayFirst, monthFirst };
}

/** The usual formats by name. */
const NAMED: Record<string, string> = {
  general: 'General',
  text: '@',
  integer: '#,##0',
  number: '#,##0.00',
  percent: '0.0%',
  date: 'yyyy-mm-dd',
  time: 'h:mm',
  datetime: 'yyyy-mm-dd h:mm',
};
/** A format's code: of one that has a name, or the code itself, if it can be one. */
export function codeFor(format: string, currency = '$'): string | undefined {
  const name = format.trim().toLowerCase();
  if (name === 'currency' || name === 'money') return `${currency}#,##0.00`;
  if (NAMED[name]) return NAMED[name];
  const code = format.trim();
  const left = bare(code).replace(/AM\/PM|A\/P|General|E[+-]/gi, '');
  if (
    !code ||
    code.length > 100 ||
    /[^0#?.,%/@;:\s()+\-ymdhsYMDHS$€£¥￥₩₹年月日时分秒元[\]]/.test(left)
  )
    return undefined;
  return /[0#?@ymdhs]/i.test(left) || /general/i.test(code) ? code : undefined;
}

const MONTH_AND_DIGITS =
  /^(?:\d{1,4}[-/\s.]*)?(?:jan|feb|mar|apr|may|june?|july?|aug|sept?|oct|nov|dec)[a-z]*[-/\s.,]*\d{0,4}$/i;
/** Whether Excel would make something else of a text that is written into a cell: 00123, 1-2, Mar 5. */
export const looksTyped = (text: string): boolean =>
  /^['=+\-@#]/.test(text) ||
  /^(?:true|false)$/i.test(text) ||
  /^\s*[\d.,$¥€£(][\d\s.,:/()\-+%$¥€£]*(?:e[+-]?\d+)?\s*(?:am|pm|a|p)?\s*$/i.test(text) ||
  /^\s*\d{1,4}\s*[年月日时:：]/.test(text) ||
  (/\d/.test(text) && MONTH_AND_DIGITS.test(text.trim())) ||
  numberIn(text) !== undefined;
/** A value as it has to be written to stay what it is. */
export const kept = <T>(value: T): T | string =>
  typeof value === 'string' && value !== '' && looksTyped(value) ? `'${value}` : value;
