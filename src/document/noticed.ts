// What looks wrong in a document as a whole: terms in several spellings, headings that are only
// bold, numbers out of order, looks that differ. It is what the model is told, and what a look at
// the result is held against.
import { flaws, hanShare, type Flaw } from './tidy';
import type { Edit, Look, Paragraph } from './types';

export interface Noticed {
  kind:
    | Flaw['kind']
    /** One term in several spellings, each with how often it comes. */
    | 'spellings'
    | 'dates'
    | 'quotes'
    /** Text that is meant as a heading. */
    | 'headings'
    /** A level is left out. */
    | 'levels'
    /** Headings whose numbers are counted together have different levels. */
    | 'uneven'
    /** Typed numbers that are out of order, each with the one it has to be. */
    | 'numbers'
    /** Lists that are typed. */
    | 'dashes'
    /** Paragraphs that look different from most of their kind. */
    | 'looks'
    | 'empty';
  /** The paragraphs, by number. */
  at: number[];
  /** A few examples. */
  words: string[];
}
const MOST_WORDS = 8;
const isEmpty = ({ text }: Paragraph) => !text.trim();
/** Text of the document itself: no heading, item, cell or anything that Word makes. */
export const isBody = (one: Paragraph) =>
  !one.level && !one.item && !one.cell && (!one.key || one.key === 'normal') && !isEmpty(one);

/** Slips of form, kind by kind. */
function form(paragraphs: Paragraph[]): Noticed[] {
  const kinds = new Map<Flaw['kind'], Noticed>();
  paragraphs.forEach(({ text, key }, i) => {
    if (key === 'contents') return;
    for (const { kind, words } of flaws(text)) {
      const own = kinds.get(kind) ?? { kind, at: [], words: [] };
      kinds.set(kind, own);
      if (!own.at.includes(i + 1)) own.at.push(i + 1);
      if (own.words.length < MOST_WORDS && !own.words.includes(words)) own.words.push(words);
    }
  });
  return [...kinds.values()];
}

/** How often each way to write the same thing comes, and where. */
class Ways {
  private readonly groups = new Map<string, Map<string, number[]>>();
  add(group: string, way: string, at: number) {
    const ways = this.groups.get(group) ?? new Map<string, number[]>();
    this.groups.set(group, ways.set(way, [...(ways.get(way) ?? []), at]));
  }
  /** The groups with more than one way, the most common first. */
  several(): { ways: [way: string, at: number[]][] }[] {
    return [...this.groups.values()]
      .filter(({ size }) => size > 1)
      .map((ways) => ({ ways: [...ways].sort((a, b) => b[1].length - a[1].length) }));
  }
}
const unique = (numbers: number[]) => [...new Set(numbers)].sort((a, b) => a - b);
const counted = (ways: [string, number[]][]) => ways.map(([way, at]) => `${way} ×${at.length}`);

/** The same word in British and American English. */
const BOTH_WAYS: [RegExp, string][] = [
  [/^(col|fav|lab|behavi|hon|neighb|harb|flav|hum|rum|vap|endeav)ou?r/, '$1or'],
  [/^(.{3,})(?:is|iz)(e[drs]?|es|ers|ing|ations?)$/, '$1iz$2'],
  [/^(.{3,})(?:ys|yz)(e[drs]?|es|ing)$/, '$1yz$2'],
  [/^(cent|theat|lit|fib)(?:re|er)(s?)$/, '$1er$2'],
  [/^(catalog|dialog)(?:ue)?(s?)$/, '$1$2'],
  [/^(travel|cancel|label|model|level|fuel|signal|total)l?(ed|ing|ers?)$/, '$1$2'],
  [/^gr[ae]y(s?)$/, 'gray$1'],
  [/^program(?:me)?(s?)$/, 'program$1'],
  [/^(judg|acknowledg)e?ment(s?)$/, '$1ment$2'],
];
/** Chinese words that are written in two ways, or that only sound alike. */
const HAN_WAYS = [
  ...['其它/其他', '撤消/撤销', '图象/图像', '录象/录像', '订单/定单', '定金/订金', '惟一/唯一'],
  ...['交待/交代', '成份/成分', '身分/身份', '缺省/默认', '联接/连接', '车箱/车厢', '介面/界面'],
].map((pair) => pair.split('/'));
/** What stands before a noun: the Customer. */
const NOUN =
  /\b(?:the|an?|this|that|each|any|every|no|such|our|your|its)\s+([A-Za-z][a-z]{3,})\b/gi;

function spellings(paragraphs: Paragraph[]): Noticed[] {
  const words = new Ways();
  const terms = new Ways();
  const han = new Ways();
  paragraphs.forEach(({ text, level, key }, i) => {
    if (key === 'contents') return;
    for (const [word] of text.matchAll(/\b[A-Za-z]+(?:-[A-Za-z]+)*\b/g)) {
      const own = word.toLowerCase();
      if (own.length < 4 || (/[A-Z]/.test(word.slice(1)) && !own.includes('-'))) continue;
      const solid = own.replace(/-/g, '');
      const [rule, now] = BOTH_WAYS.find(([way]) => way.test(solid)) ?? [];
      words.add(rule ? solid.replace(rule, now!) : solid, own, i + 1);
    }
    // In headings many words have a capital.
    if (!level)
      for (const [, word] of text.matchAll(NOUN)) terms.add(word.toLowerCase(), word, i + 1);
    HAN_WAYS.forEach((pair, group) => {
      for (const way of pair)
        for (const _ of text.matchAll(new RegExp(way, 'g'))) han.add(String(group), way, i + 1);
    });
  });
  const defined = terms.several().filter(({ ways }) => {
    const [name] = ways.filter(([way]) => /^[A-Z]/.test(way));
    const all = ways.reduce((sum, [, at]) => sum + at.length, 0);
    return name && name[1].length > 1 && name[1].length * 2 >= all;
  });
  return [...words.several(), ...defined, ...han.several()].map(({ ways }) => ({
    ...{ kind: 'spellings', words: counted(ways) },
    at: unique(ways.flatMap(([, at]) => at)),
  }));
}

const MONTH =
  '(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sept?(?:ember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)';
const YEAR = '(?:19|20)\\d{2}';
const DATES = [
  `\\b\\d{1,2}(?:st|nd|rd|th)? ${MONTH}\\.?,? ${YEAR}\\b`,
  `\\b${MONTH}\\.? \\d{1,2}(?:st|nd|rd|th)?, ${YEAR}\\b`,
  `\\b${YEAR}-\\d{2}-\\d{2}\\b`,
  `\\b${YEAR}/\\d{1,2}/\\d{1,2}\\b`,
  `\\b\\d{1,2}/\\d{1,2}/${YEAR}\\b`,
  `\\b\\d{1,2}\\.\\d{1,2}\\.${YEAR}\\b`,
  `${YEAR}\\s?年\\s?\\d{1,2}\\s?月\\s?\\d{1,2}\\s?日`,
].map((one) => new RegExp(one, 'g'));
/** Dates in several forms, by one of each, and where the less common ones are. */
function dates(paragraphs: Paragraph[]): Noticed[] {
  const forms = DATES.map(() => ({ first: '', at: [] as number[] }));
  paragraphs.forEach(({ text }, i) =>
    DATES.forEach((date, form) => {
      for (const [words] of text.matchAll(date)) {
        forms[form].first ||= words;
        forms[form].at.push(i + 1);
      }
    }),
  );
  return several(
    'dates',
    forms.map(({ first, at }) => [first, at]),
  );
}
/** Quotes of two kinds. */
function quotes(paragraphs: Paragraph[]): Noticed[] {
  const count = (sign: RegExp, by: number) =>
    paragraphs.flatMap(({ text }, i) =>
      Array.from({ length: Math.floor((text.match(sign)?.length ?? 0) / by) }, () => i + 1),
    );
  return several('quotes', [
    ['“ ”', count(/“/g, 1)],
    ['" "', count(/"/g, 2)],
  ]);
}
function several(kind: 'dates' | 'quotes', all: [string, number[]][]): Noticed[] {
  const ways = all.filter(([, at]) => at.length).sort((a, b) => b[1].length - a[1].length);
  if (ways.length < 2) return [];
  return [{ kind, at: unique(ways.slice(1).flatMap(([, at]) => at)), words: counted(ways) }];
}

const DIGITS = '一二三四五六七八九';
function fromHan(words: string): number {
  if (/^\d+$/.test(words)) return Number(words);
  const [, tens, ones] = /^([一二三四五六七八九]?十)?([一二三四五六七八九])?$/.exec(words) ?? [];
  const ten = tens ? (tens.length > 1 ? DIGITS.indexOf(tens[0]) + 1 : 1) * 10 : 0;
  return ten + (ones ? DIGITS.indexOf(ones) + 1 : 0);
}
function toHan(value: number): string {
  const [tens, ones] = [Math.floor(value / 10), value % 10];
  return `${tens > 1 ? DIGITS[tens - 1] : ''}${tens ? '十' : ''}${ones ? DIGITS[ones - 1] : ''}`;
}
/** A number that is typed at the beginning of a paragraph. */
export interface Typed {
  /** 1.2 is [1, 2]. */
  parts: number[];
  /** What kind of number it is: those of one kind are counted together. */
  kind: string;
  length: number;
  /** The same with other numbers. */
  as: (parts: number[]) => string;
}
export function typedNumber(text: string): Typed | undefined {
  const [decimal, digits, sign] =
    /^(\d{1,2}(?:\.\d{1,2})*)([.)、．]?)(?=\s|[\u4e00-\u9fff])/.exec(text) ?? [];
  // 0.21.0 is a version.
  if (decimal && digits && /(?:^|\.)0/.test(digits)) return undefined;
  if (decimal && digits)
    return {
      ...{ parts: digits.split('.').map(Number), kind: '1', length: decimal.length },
      as: (parts) => parts.join('.') + sign,
    };
  const [han, before, number, after] =
    /^(第|[（(])?([一二三四五六七八九十]{1,3}|(?!^)\d{1,2})([、.．]|[）)]|[章节条篇部])/.exec(
      text,
    ) ?? [];
  // 第 goes with 章, brackets with brackets, and a bare number with 、.
  const kind = `${before ?? ''}${after ?? ''}`;
  if (!han || !/^(?:第[章节条篇部]|[（(][）)]|[、.．])$/.test(kind) || !fromHan(number))
    return undefined;
  return {
    ...{ parts: [fromHan(number)], kind, length: han.length },
    as: ([value]) => `${before ?? ''}${/^\d/.test(number) ? value : toHan(value)}${after}`,
  };
}
/** The clauses of a contract are counted through all of its chapters. */
const RUNS_ON = '第条';
/** Whether a paragraph has a typed number that is counted: a heading, or a clause of a contract. */
function countedNumber({ text, level, item, cell }: Paragraph): Typed | undefined {
  if (item || cell) return undefined;
  const typed = typedNumber(text);
  return typed && (level || typed.parts.length > 1 || typed.kind === RUNS_ON) ? typed : undefined;
}
/**
 * Typed numbers of headings and clauses that are out of order: what has to be written instead,
 * when everything is counted from the first one on. After something moved they are counted as they
 * were `before`: from the same number on, and anew only as often as then.
 */
export function headingNumbers(paragraphs: Paragraph[], before?: Paragraph[]): Map<number, Edit> {
  const wrong = new Map<number, Edit>();
  const first = new Map<string, number>();
  const starts = new Map<string, number>();
  for (const one of before ?? []) {
    const { parts, kind } = countedNumber(one) ?? {};
    if (!parts || !kind || parts.length > 1) continue;
    if (!first.has(kind)) first.set(kind, parts[0]);
    if (parts[0] === 1) starts.set(kind, (starts.get(kind) ?? 0) + 1);
  }
  /** A number that begins anew, where that is how the document is counted. */
  const beginsAnew = (kind: string, value: number) =>
    value === 1 && (!before || (starts.get(kind) ?? 0) > 1);
  /** The last number of each kind, and the level of its heading. */
  const last = new Map<string, { value: number; level: number }>();
  let decimal: number[] = [];
  paragraphs.forEach((one, i) => {
    const { level = 9 } = one;
    const typed = countedNumber(one);
    // What is under another heading is counted anew.
    for (const [kind, own] of last)
      if (one.level && kind !== RUNS_ON && kind !== typed?.kind && own.level > level)
        last.delete(kind);
    if (!typed) return;
    const { parts, kind, length, as } = typed;
    let now: number[];
    if (kind === '1') {
      const depth = parts.length;
      const above = decimal.slice(0, depth - 1);
      // The first of all may begin anywhere, and one below another at 1.
      if (!decimal.length) now = depth === 1 ? [first.get(kind) ?? parts[0]] : parts;
      else if (above.length < depth - 1) now = parts;
      else now = [...above, decimal.length >= depth ? decimal[depth - 1] + 1 : 1];
      if (depth === 1 && decimal.length && beginsAnew(kind, parts[0])) now = parts;
      decimal = now;
    } else {
      const own = last.get(kind);
      now = [own ? own.value + 1 : last.size || !first.has(kind) ? parts[0] : first.get(kind)!];
      if (own && beginsAnew(kind, parts[0])) now = parts;
      last.set(kind, { value: now[0], level });
    }
    if (now.join('.') !== parts.join('.')) wrong.set(i + 1, { from: 0, to: length, text: as(now) });
  });
  return wrong;
}
/**
 * Paragraphs in which those that are only bold text and have a number count as headings: at the
 * level of others with such a number, or at the first where there are no others.
 */
export function asHeadings(paragraphs: Paragraph[]): Paragraph[] {
  const typed = new Set(typedHeadings(paragraphs));
  const kindOf = (at: number) => (typed.has(at) ? typedNumber(paragraphs[at - 1].text)?.kind : '');
  return paragraphs.map((one, i) => {
    const kind = kindOf(i + 1);
    if (!kind) return one;
    const like = paragraphs.find(({ text, level }) => level && typedNumber(text)?.kind === kind);
    const others = paragraphs.filter((_, n) => kindOf(n + 1) === kind).length;
    return like || others > 1 ? { ...one, level: like?.level ?? 1 } : one;
  });
}
function numbers(paragraphs: Paragraph[]): Noticed[] {
  const wrong = [...headingNumbers(asHeadings(paragraphs))];
  if (!wrong.length) return [];
  const words = wrong.map(
    ([at, { to, text }]) => `${paragraphs[at - 1].text.slice(0, to)} → ${text}`,
  );
  return [{ kind: 'numbers', at: wrong.map(([at]) => at), words: words.slice(0, MOST_WORDS) }];
}

/** A list that is typed: what each of its lines begins with. */
const TYPED_ITEM =
  /^\s*(?:([-*•·●▪◦‣–—])\s|(\d{1,2})([.)、])\s?(?=\D)|[（(](\d{1,2})[）)]|([①-⑳]))\s*\S/;
/** An item without the sign that was typed before it. */
export function withoutSign(text: string): string {
  const typed = TYPED_ITEM.exec(text);
  // What was found ends with the first character of the words.
  return typed ? text.slice(typed[0].length - 1) : text;
}
/** The paragraphs of lists that are typed, list by list. */
export function typedLists(paragraphs: Paragraph[]): number[][] {
  const lists: number[][] = [];
  let kind = '';
  paragraphs.forEach((one, i) => {
    const [, dash, number, sign, inside, circled] =
      (isBody(one) && TYPED_ITEM.exec(one.text)) || [];
    const own = dash ?? sign ?? (inside && '()') ?? (circled && '①') ?? '';
    const last = lists[lists.length - 1];
    // A number that begins a list is 1.
    if (own && own === kind) last.push(i + 1);
    else if (own && (dash || Number(number ?? inside ?? 1) === 1)) lists.push([i + 1]);
    kind = own && lists.some((list) => list.includes(i + 1)) ? own : '';
  });
  return lists.filter(({ length }) => length > 1);
}

/** A heading isn’t longer, and doesn’t end like a sentence. */
export const isShort = (text: string) =>
  text.trim().length <= (hanShare(text) > 0.3 ? 30 : 60) && !/[.。!！?？;；,，:：]\s*$/.test(text);
/** Text that is meant as a heading: bold or larger, or numbered like those that are. */
export function typedHeadings(paragraphs: Paragraph[]): number[] {
  const body = paragraphs.filter((one) => isBody(one) && !isShort(one.text));
  const size = mostOf(body.map(({ look }) => look.size));
  const listed = new Set(typedLists(paragraphs).flat());
  const kinds = new Set(
    paragraphs.flatMap(({ text, level }) => (level ? (typedNumber(text)?.kind ?? []) : [])),
  );
  return paragraphs.flatMap((one, i) => {
    const next = paragraphs.slice(i + 1).find((other) => !isEmpty(other));
    if (!isBody(one) || !isShort(one.text) || !next || listed.has(i + 1)) return [];
    const { look, text } = one;
    const isLarger = size !== undefined && (look.size ?? 0) >= size + 1.5;
    const typed = typedNumber(text);
    const isNumbered = typed && kinds.has(typed.kind);
    // What follows is longer, or a list or a table.
    const leads = next.item || next.cell || (!next.level && next.text.length > text.length * 1.5);
    return (look.bold || isLarger || isNumbered) && leads ? [i + 1] : [];
  });
}
function findLevels(paragraphs: Paragraph[]): number[] {
  const levels = paragraphs.map(({ level = 0 }) => level);
  const numberOf = ({ text }: Paragraph) => {
    const { kind, parts } = typedNumber(text) ?? {};
    return kind && parts ? `${kind} ${parts.length}` : undefined;
  };
  /** The kinds of such lines, in the order they come: a later one is below those before it. */
  const kinds: string[] = [];
  for (const at of typedHeadings(paragraphs)) {
    const own = paragraphs[at - 1];
    const number = numberOf(own);
    const like = number && paragraphs.find((one) => one.level && numberOf(one) === number);
    if (like) {
      levels[at - 1] = like.level!;
      continue;
    }
    const kind = number ?? `${own.look.size ?? ''} ${own.look.bold ?? ''}`;
    if (!kinds.includes(kind)) kinds.push(kind);
    let above = at - 2;
    while (above >= 0 && !paragraphs[above].level) above--;
    const level = (paragraphs[above]?.level ?? 0) + kinds.indexOf(kind) + 1;
    levels[at - 1] = Math.min(9, level);
  }
  return levels;
}
const known = new WeakMap<Paragraph[], number[]>();
/**
 * The level that each paragraph has as a heading, and 0 where it is none. A short line that is
 * bold or larger and leads a text counts as well: many documents have no other headings.
 */
export function levelsOf(paragraphs: Paragraph[]): number[] {
  const levels = known.get(paragraphs) ?? findLevels(paragraphs);
  known.set(paragraphs, levels);
  return levels;
}
function headings(paragraphs: Paragraph[]): Noticed[] {
  const at = typedHeadings(paragraphs);
  const words = at.slice(0, MOST_WORDS).map((one) => paragraphs[one - 1].text.trim());
  const levels: Noticed = { kind: 'levels', at: [], words: [] };
  let last = 0;
  paragraphs.forEach(({ level }, i) => {
    if (!level) return;
    if (last && level > last + 1) {
      levels.at.push(i + 1);
      levels.words.push(`from ${last} to ${level}`);
    }
    last = level;
  });
  return [
    ...(at.length ? [{ kind: 'headings' as const, at, words }] : []),
    ...(levels.at.length ? [levels] : []),
  ];
}
/** Headings that are counted together, such as 1., 2. and 3., and aren't of one level. */
function uneven(paragraphs: Paragraph[]): Noticed[] {
  interface Series {
    kind: string;
    last: number;
    at: number[];
  }
  const all: Series[] = [];
  const levelOf = (at: number) => paragraphs[at - 1].level!;
  paragraphs.forEach(({ text, level }, i) => {
    const typed = level ? typedNumber(text) : undefined;
    if (!typed) return;
    const own = typed.parts[typed.parts.length - 1];
    // 1.1 and 1.2 belong together, and 2.1 doesn't.
    const kind = `${typed.kind} ${typed.parts.slice(0, -1).join('.')}`;
    const open = all.filter((one) => one.kind === kind && one.last < own).reverse();
    const series =
      own > 1
        ? (open.find(({ at }) => at.some((one) => levelOf(one) === level)) ??
          open.find(({ last }) => last === own - 1) ??
          open[0])
        : undefined;
    if (!series) return void all.push({ kind, last: own, at: [i + 1] });
    series.last = own;
    series.at.push(i + 1);
  });
  return all.flatMap(({ at }): Noticed[] => {
    const levels = unique(at.map(levelOf));
    if (levels.length < 2) return [];
    const count = (level: number) => at.filter((one) => levelOf(one) === level).length;
    const [most, next] = [...levels].sort((a, b) => count(b) - count(a));
    // Of two nobody can tell which one is right.
    if (count(most) === count(next))
      return [{ kind: 'uneven', at, words: [`levels ${levels.join(' and ')}`] }];
    const others = at.filter((one) => levelOf(one) !== most);
    const strange = unique(others.map(levelOf)).join(' and ');
    return [{ kind: 'uneven', at: others, words: [`level ${strange}, most have level ${most}`] }];
  });
}
function dashes(paragraphs: Paragraph[]): Noticed[] {
  const lists = typedLists(paragraphs);
  if (!lists.length) return [];
  const words = lists
    .slice(0, MOST_WORDS)
    .map(([first]) => paragraphs[first - 1].text.trim().slice(0, 30));
  return [{ kind: 'dashes', at: lists.flat(), words }];
}

/** What most of at least three have, if two thirds do. */
function mostOf<T>(values: (T | undefined)[]): T | undefined {
  const counts = new Map<T, number>();
  for (const value of values)
    if (value !== undefined) counts.set(value, (counts.get(value) ?? 0) + 1);
  const [most] = [...counts].sort((a, b) => b[1] - a[1]);
  const all = [...counts.values()].reduce((sum, count) => sum + count, 0);
  return most && most[1] >= 3 && most[1] * 3 >= all * 2 ? most[0] : undefined;
}
const LOOK_KEYS = ['font', 'size', 'color', 'align', 'line'] as const;
/** Paragraphs that are held against each other: headings of one level, items, and longer text. */
export function kindOf(one: Paragraph): string | undefined {
  if (one.level) return `heading ${one.level}`;
  if (one.item && !one.cell) return 'item';
  return isBody(one) && !isShort(one.text) ? 'body' : undefined;
}
/** How most paragraphs of a kind look, as far as most of them agree. */
export function commonLook(paragraphs: Paragraph[], kind: string): Look {
  const own = paragraphs.filter((one) => kindOf(one) === kind);
  return Object.fromEntries(
    LOOK_KEYS.flatMap((key) => {
      const most = mostOf<string | number>(own.map(({ look }) => look[key]));
      return most === undefined ? [] : [[key, most]];
    }),
  );
}
const named = (look: Look, keys: (keyof Look)[]): string => {
  if (keys.length === 1 && keys[0] === 'size') return String(look.size);
  return keys.map((key) => (key === 'line' ? `${look.line} lines` : String(look[key]))).join(' ');
};
function looks(paragraphs: Paragraph[]): Noticed[] {
  const all = paragraphs.map(kindOf);
  const common = new Map<string, Look>();
  for (const kind of all)
    if (kind && !common.has(kind)) common.set(kind, commonLook(paragraphs, kind));
  const kinds = new Map<string, Noticed>();
  paragraphs.forEach(({ look }, i) => {
    const kind = all[i];
    if (!kind) return;
    const most = common.get(kind)!;
    const keys = LOOK_KEYS.filter(
      (key) => most[key] !== undefined && look[key] !== undefined && look[key] !== most[key],
    );
    if (!keys.length) return;
    const only = keys.length === 1 && keys[0] === 'size' ? 'size ' : '';
    const words = `${only}${named(look, keys)}, most have ${named(most, keys)}`;
    const own = kinds.get(kind + words) ?? { kind: 'looks', at: [], words: [words] };
    kinds.set(kind + words, own);
    own.at.push(i + 1);
  });
  return [...kinds.values()];
}
function empty(paragraphs: Paragraph[]): Noticed[] {
  const at = paragraphs.flatMap((one, i) => {
    // Between two tables there has to be one.
    const isNeeded = paragraphs[i - 1]?.cell && paragraphs[i + 1]?.cell;
    return isEmpty(one) && !one.cell && !isNeeded && i < paragraphs.length - 1 ? [i + 1] : [];
  });
  return at.length > 1 ? [{ kind: 'empty', at, words: [] }] : [];
}

/** What looks wrong in a document, the slips of form first. */
export const noticed = (paragraphs: Paragraph[]): Noticed[] =>
  [form, spellings, dates, quotes, headings, uneven, numbers, dashes, looks, empty].flatMap(
    (find) => find(paragraphs),
  );
