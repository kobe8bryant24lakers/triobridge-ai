import { levelsOf, type Noticed } from '../../document/noticed';
import type { CommentInfo, Paragraph } from '../../document/types';
import type { Only } from './desk';
import { sectionAt, selectedIn, topLevel, type DocRead, type Stretch } from './read';

/** As much of a document as goes to the model at once. */
export const DOC_ROOM = 60_000;
const OUTLINE_ROOM = 6000;
/** A part may end earlier than it has to, so that the next one begins with a heading. */
const FULL_ENOUGH = 0.5;

const STYLES: Partial<Record<NonNullable<Paragraph['key']>, string>> = {
  ...{ title: 'Title', subtitle: 'Subtitle', quote: 'Quote', caption: 'Caption' },
};
/** ¶12, or ¶12–¶15. */
export const placeOf = ({ from, to }: Stretch) => (from === to ? `¶${from}` : `¶${from}–¶${to}`);
/** Numbers as places: ¶2, ¶4–¶6. */
export function placesOf(at: number[], most = 12): string {
  const stretches: Stretch[] = [];
  for (const one of [...new Set(at)].sort((a, b) => a - b)) {
    const last = stretches[stretches.length - 1];
    if (last && one === last.to + 1) last.to = one;
    else stretches.push({ from: one, to: one });
  }
  const more = stretches.length - most;
  return stretches.slice(0, most).map(placeOf).join(', ') + (more > 0 ? ` and ${more} more` : '');
}

function commentText({ id, author, on, text, replies, resolved }: CommentInfo): string {
  const words = on.length > 60 ? `${on.slice(0, 60)}…` : on;
  const answers = replies.map((one) => ` — ${one.author}: ${one.text}`).join('');
  return ` [comment ${id} by ${author}${words ? ` on “${words}”` : ''}: ${text}${answers}${resolved ? ' (resolved)' : ''}]`;
}
function sayOf(one: Paragraph, isHeading: boolean): string {
  const { text, level, item, key, style } = one;
  if (!text.trim()) return '(empty)';
  // A line break within a paragraph.
  const words = text.replace(/[\n\v]/g, ' ⏎ ').trimEnd();
  if (level) return `${'#'.repeat(level)} ${words}`;
  if (item) return `${'  '.repeat(item.depth)}${item.sign} ${words}`;
  // It is one by its looks only.
  if (isHeading) return `**${words}**`;
  const name = key === 'normal' ? undefined : key ? STYLES[key as keyof typeof STYLES] : style;
  return name ? `(${name}) ${words}` : words;
}
/** A paragraph, or what goes together: a table, or what Word makes by itself. */
interface Unit extends Stretch {
  text: string;
  level?: number;
}
function unitsOf({ info }: DocRead): Unit[] {
  const { paragraphs, tables, comments } = info;
  const own = (at: number) => comments.filter((one) => one.at === at).map(commentText);
  const levels = levelsOf(paragraphs);
  const units: Unit[] = [];
  for (let i = 0; i < paragraphs.length; i++) {
    const at = i + 1;
    const { cell, key, tracked } = paragraphs[i];
    const level = levels[i];
    let last = i;
    if (key === 'contents') {
      while (paragraphs[last + 1]?.key === 'contents') last++;
      const text = `${placeOf({ from: at, to: last + 1 })} (table of contents, made by Word)`;
      units.push({ from: at, to: last + 1, text });
    } else if (cell) {
      while (paragraphs[last + 1]?.cell?.table === cell.table) last++;
      const { rows, columns } = tables[cell.table - 1];
      const cells: string[][] = [];
      // Which numbers its rows have: a model would count each of them as one paragraph.
      const places: Stretch[] = [];
      for (let one = i; one <= last; one++) {
        const { row, column } = paragraphs[one].cell!;
        (places[row - 1] ??= { from: one + 1, to: one + 1 }).to = one + 1;
        const words = paragraphs[one].text.replace(/[\n\v]/g, ' ').trim() + own(one + 1).join('');
        const line = (cells[row - 1] ??= []);
        line[column - 1] = line[column - 1] ? `${line[column - 1]} / ${words}` : words;
      }
      const lines = cells.map(
        (row, r) =>
          `  row ${r + 1} (${placeOf(places[r])}): ${Array.from(row, (one) => one ?? '').join(' | ')}`,
      );
      const head = `TABLE ${cell.table}, ${placeOf({ from: at, to: last + 1 })}, ${rows} rows × ${columns} columns`;
      units.push({ from: at, to: last + 1, text: [head, ...lines].join('\n') });
    } else {
      const text = `¶${at} ${sayOf(paragraphs[i], level > 0)}${own(at).join('')}${tracked ? ' {tracked changes}' : ''}`;
      units.push({ from: at, to: at, text, ...(level && { level }) });
    }
    i = last;
  }
  return units;
}
/** A document of which only some words may be seen. Of a table the other cells are there, empty. */
function cutTo({ info, ...read }: DocRead, { from, to }: Only): DocRead {
  const paragraphs = info.paragraphs.map((one, i) => {
    const at = i + 1;
    if (at < from.at || at > to.at) return { ...one, text: '…' };
    const [start, end] = [
      at === from.at ? from.offset : 0,
      at === to.at ? to.offset : one.text.length,
    ];
    return { ...one, text: one.text.slice(start, end), tracked: false };
  });
  return { ...read, info: { ...info, paragraphs, comments: [] } };
}
const sizeOf = (units: Unit[]) => units.reduce((sum, { text }) => sum + text.length + 1, 0);
const textOf = (units: Unit[]) => units.map(({ text }) => text).join('\n');

export interface Listing {
  text: string;
  /** The paragraphs that are shown in full. */
  shown: Stretch;
  /** Where the next part begins, when there is one. */
  next?: number;
  part: number;
  parts: number;
}
/**
 * The document as text. One that is too long is shown as an outline with one part in full, from
 * the paragraph `from` on, and what is `asked` for besides. With a `scope`, its parts are only of
 * that. With `only`, nothing else is shown at all.
 */
export function docListing(
  read: DocRead,
  {
    most = DOC_ROOM,
    from = 1,
    asked = [],
    part: count = 1,
    scope,
    only,
  }: {
    most?: number;
    from?: number;
    asked?: Stretch[];
    /** Which of the parts it is. */
    part?: number;
    scope?: Stretch;
    only?: Only;
  } = {},
): Listing {
  const { paragraphs } = read.info;
  const all = only ? { from: only.from.at, to: only.to.at } : { from: 1, to: paragraphs.length };
  const units = (only ? unitsOf(cutTo(read, only)) : unitsOf(read)).filter(
    ({ from: own, to }) => to >= all.from && own <= all.to,
  );
  if (sizeOf(units) <= most) return { text: textOf(units), shown: all, part: 1, parts: 1 };
  const outline = only ? '' : outlineOf(units, paragraphs);
  const { from: first, to: end } = scope ?? all;
  const start = Math.max(
    0,
    units.findIndex(({ to }) => to >= Math.max(from, first)),
  );
  const beyond = units.findIndex((one) => one.from > end);
  const stop = beyond > start ? beyond : units.length;
  const wanted = units.filter((one) =>
    asked.some((own) => one.to >= own.from && one.from <= own.to),
  );
  let also = 0;
  const besides = wanted.filter(({ text }) => (also += text.length + 1) <= most / 4);
  const room = most - outline.length - sizeOf(besides);
  let last = start;
  let size = 0;
  // One that is longer than all the room there is goes alone.
  while (last < stop && (last === start || size + units[last].text.length < room))
    size += units[last++].text.length + 1;
  if (last < stop)
    for (let i = last; i > start + 1; i--) {
      const kept = sizeOf(units.slice(start, i));
      if (kept < room * FULL_ENOUGH) break;
      if (!units[i].level) continue;
      last = i;
      size = kept;
      break;
    }
  const part = units.slice(start, last);
  const shown = { from: part[0].from, to: part[part.length - 1].to };
  const parts = count + Math.ceil(sizeOf(units.slice(last, stop)) / size - 0.05);
  const others = besides.filter((one) => one.to < shown.from || one.from > shown.to);
  const text = [
    ...(outline ? [`OUTLINE\n${outline}`] : []),
    ...(others.length ? [`ALSO SHOWN\n${textOf(others)}`] : []),
    `PART ${count} of about ${parts}: ${placeOf(shown)} of ${placeOf(all)}, in full\n${textOf(part)}`,
  ].join('\n\n');
  return { text, shown, ...(last < stop && { next: units[last].from }), part: count, parts };
}
/** The headings with the paragraphs that are under them, as many levels as there is room for. */
function outlineOf(units: Unit[], paragraphs: Paragraph[]): string {
  for (let most = 9; most > 0; most--) {
    const text = units
      .filter(({ level }) => level && level <= most)
      .map((one) => `${one.text} (${placeOf(sectionAt(paragraphs, one.from))})`)
      .join('\n');
    if (text.length <= OUTLINE_ROOM) return text;
  }
  return '';
}
/** Some paragraphs, as they are shown in the listing. */
export const stretchListing = (read: DocRead, stretches: Stretch[]): string =>
  textOf(
    unitsOf(read).filter((one) =>
      stretches.some((own) => one.to >= own.from && one.from <= own.to),
    ),
  );

const HAN_NUMBER = '[一二两三四五六七八九十\\d]{1,3}';
const COUNTED = 'first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth'.split('|');
const WORDS = 'one|two|three|four|five|six|seven|eight|nine|ten'.split('|');
/** 三, 3 and third are 3. The last one is -1. */
function numberOf(words: string): number {
  const own = words.trim().toLowerCase();
  if (own === 'last' || own === '最后') return -1;
  if (/^\d+/.test(own)) return parseInt(own, 10);
  const counted = Math.max(COUNTED.indexOf(own), WORDS.indexOf(own));
  if (counted >= 0) return counted + 1;
  const digits = '一二三四五六七八九';
  const [, tens, ones] =
    /^(?:([一二两三四五六七八九])?十)?([一二两三四五六七八九])?$/.exec(own.replace(/两/g, '二')) ??
    [];
  const ten = own.includes('十') ? (tens ? digits.indexOf(tens) + 1 : 1) * 10 : 0;
  return ten + (ones ? digits.indexOf(ones) + 1 : 0);
}
const nth = <T>(all: T[], number: number): T | undefined =>
  number < 0 ? all[all.length - 1] : all[number - 1];
/** A heading without its number. */
const titleOf = (text: string) =>
  text
    .replace(
      /^\s*(?:\d+(?:\.\d+)*[.)、．]?|第[一二三四五六七八九十\d]+[章节条篇部分]*|[（(]?[一二三四五六七八九十]+[）)、.．])\s*/,
      '',
    )
    .trim();
const escaped = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** What stands before and behind a short Chinese title that a request names. */
const BEFORE_TITLE = /(?:^|[把将在从到给对和与跟及的是下看写改]|[^\u4e00-\u9fff])$/;
const AFTER_TITLE =
  /^(?:$|[^\u4e00-\u9fff]|[这那里中的和与跟及移放改删写缩都也再先]|部分|一?[节章条段]|[上下前后]面|[之以]?[前后])/;
export interface NamedPlaces {
  words: string;
  at: Stretch[];
  /** It is what is selected, or where the cursor is. */
  here?: boolean;
}
/** “The third one” is a paragraph after a request about the second paragraph. */
function inFull(words: string, before: string): string {
  const others = '(?=$|[\\s，,。.!！?？]|也|呢|同样|一样|改|写)';
  const english = new RegExp(`\\b(${COUNTED.join('|')}|last) one\\b`, 'gi');
  const chinese = new RegExp(`(第\\s*${HAN_NUMBER}\\s*|最后一?)个${others}`, 'g');
  const inEnglish = /\bparagraphs?\b/i.test(before)
    ? words.replace(english, '$1 paragraph')
    : words;
  return before.includes('段') ? inEnglish.replace(chinese, '$1段') : inEnglish;
}
/**
 * What the words of a request name, which models count and find badly: the second paragraph, a
 * section by its title or number, a table, and words in quotes.
 */
export function namedIn(given: string, { info }: DocRead, before = ''): NamedPlaces[] {
  const words = inFull(given, before);
  const { paragraphs, tables } = info;
  const found: (NamedPlaces & { place: number })[] = [];
  const add = (place: number, own: string, at: (Stretch | undefined)[]) => {
    const places = at.filter((one): one is Stretch => one !== undefined);
    const isKnown = found.some((one) => one.words.toLowerCase() === own.toLowerCase());
    if (places.length && !isKnown) found.push({ words: own, at: places, place });
  };
  const single = (at: number | undefined) => (at ? { from: at, to: at } : undefined);
  const levels = levelsOf(paragraphs);
  const texts = paragraphs.flatMap((one, i) => {
    const isText = one.text.trim() && !levels[i] && !one.item && !one.cell;
    return isText && (!one.key || one.key === 'normal' || one.key === 'quote') ? [i + 1] : [];
  });
  const headings = levels.flatMap((level, i) => (level ? [{ at: i + 1, level }] : []));
  const top = topLevel(levels);

  /** Paragraphs that follow each other, of those with text. */
  const row = (from: number, to: number): Stretch | undefined => {
    const own = from > 0 ? texts.slice(from - 1, to) : [];
    return own.length ? { from: own[0], to: own[own.length - 1] } : undefined;
  };
  /** What is taken for several isn't taken for one of them once more. */
  let rest = words;
  const several = (pattern: string, at: (...numbers: string[]) => (Stretch | undefined)[]) => {
    rest = rest.replace(new RegExp(pattern, 'gi'), (all: string, ...others: unknown[]) => {
      const place = others.find((one) => typeof one === 'number') as number;
      add(place, all, at(...(others.slice(0, others.indexOf(place)) as string[])));
      return ' '.repeat(all.length);
    });
  };
  const ordinal = `(?:${COUNTED.join('|')})`;
  const inWords = `(?:${WORDS.join('|')}|\\d{1,3})`;
  const fromTo = (from: string, to: string) => [row(numberOf(from), numberOf(to))];
  const ends = (end: string, count: string) => {
    const many = Math.min(texts.length, numberOf(count));
    const isLast = /last|后/i.test(end);
    return [isLast ? row(texts.length - many + 1, texts.length) : row(1, many)];
  };
  const each = (...numbers: string[]) => numbers.map((one) => single(nth(texts, numberOf(one))));
  const [han, unit] = [`(${HAN_NUMBER})`, '(?:个|自然)?段(?!时)'];
  several(`\\bparagraphs (\\d+)\\s*(?:-|–|—|to|through)\\s*(\\d+)\\b`, fromTo);
  several(`\\bparagraphs (\\d+)\\s*(?:and|&|or|,)\\s*(\\d+)\\b`, each);
  several(`\\b(${ordinal})\\s*(?:and|&|or|,)\\s*(${ordinal}) paragraphs\\b`, each);
  several(`\\b(first|last) (${inWords}) paragraphs\\b`, ends);
  several(`第?\\s*${han}\\s*段?\\s*(?:到|至|-|–|—|~|～)\\s*第?\\s*${han}\\s*${unit}`, fromTo);
  several(`第\\s*${han}\\s*(?:、|和|与|,|，)\\s*第?\\s*${han}\\s*${unit}`, each);
  several(`(前|最后|后)\\s*(?!一\\s*段)${han}\\s*${unit}`, ends);

  const here =
    /[这本该][一]?段(?!时间|日子|话?历史)|\bth(?:is|ese) (?:paragraphs?|sentences?|lines?)\b/i.exec(
      rest,
    );
  const { selected } = info;
  if (here && selected) {
    const { from, to } = selectedIn(info) ?? { from: selected.from.at, to: selected.from.at };
    const own = paragraphs[from - 1];
    const says = from < to || (own?.text.trim() && own.key !== 'title');
    if (says) found.push({ words: here[0], at: [{ from, to }], here: true, place: here.index });
  }
  for (const { 0: all, 1: number, index } of rest.matchAll(
    new RegExp(`(?:第\\s*(${HAN_NUMBER})|(最后)一?)\\s*(?:个|自然)?段(?!时)`, 'g'),
  ))
    add(index, all, [single(nth(texts, numberOf(number ?? '最后')))]);
  for (const { 0: all, 1: before, 2: after, index } of rest.matchAll(
    new RegExp(
      `\\b(?:(${COUNTED.join('|')}|last|\\d+(?:st|nd|rd|th)) paragraph|paragraph (\\d+))\\b`,
      'gi',
    ),
  ))
    add(index, all, [single(nth(texts, numberOf(before ?? after)))]);

  const table = (number: number) => {
    const wanted = number < 0 ? tables.length : number;
    const at = paragraphs.flatMap(({ cell }, i) => (cell?.table === wanted ? [i + 1] : []));
    return at.length ? { from: at[0], to: at[at.length - 1] } : undefined;
  };
  for (const { 0: all, 1: number, index } of words.matchAll(
    new RegExp(`第\\s*(${HAN_NUMBER})\\s*(?:个|张)?表格?`, 'g'),
  ))
    add(index, all, [table(numberOf(number))]);
  // 图表 2 is a picture, and 列表 1 a list.
  for (const { 1: before, 2: all, 3: number, index } of words.matchAll(
    /(^|[^列图代发])(表格?\s*(\d+))/g,
  ))
    add(index + before.length, all, [table(Number(number))]);
  for (const { 0: all, 1: before, 2: after, index } of words.matchAll(
    new RegExp(`\\b(?:(${COUNTED.join('|')}|last) table|table (\\d+))\\b`, 'gi'),
  ))
    add(index, all, [table(numberOf(before ?? after))]);

  // By the number that a heading or a clause has, or else by its order.
  const numbered = (number: string, count: number) => {
    const own = new RegExp(`^\\s*(?:[A-Za-z]+\\s+)?${escaped(number)}(?![\\d.]*\\d)`);
    const at = paragraphs.findIndex(({ text }) => own.test(text)) + 1;
    const heading = nth(
      headings.filter(({ level }) => level === top),
      count,
    )?.at;
    const start = at || heading;
    return start ? sectionAt(paragraphs, start) : undefined;
  };
  for (const { 0: all, 1: number, 2: kind, index } of words.matchAll(
    new RegExp(`第\\s*(${HAN_NUMBER})\\s*(章|节|部分|条|篇)`, 'g'),
  ))
    add(index, all, [numbered(`第${number}${kind}`, numberOf(number))]);
  for (const { 0: all, 1: number, index } of words.matchAll(
    /\b(?:section|chapter|clause|article|part) (\d+(?:\.\d+)*)\b/gi,
  ))
    add(index, all, [numbered(number, number.includes('.') ? 0 : Number(number))]);

  for (const { at } of headings) {
    const title = titleOf(paragraphs[at - 1].text);
    if (title.length < (/[\u4e00-\u9fff]/.test(title) ? 2 : 4)) continue;
    const isLatin = /^\w/.test(title) && /\w$/.test(title);
    const own = new RegExp(isLatin ? `\\b${escaped(title)}\\b` : escaped(title), 'i').exec(words);
    if (!own) continue;
    // 期限 is a title, and also a part of 付款期限.
    const isShort = /^[\u4e00-\u9fff]{2,3}$/.test(title);
    const [start, end] = [own.index, own.index + title.length];
    if (
      isShort &&
      !(BEFORE_TITLE.test(words.slice(0, start)) && AFTER_TITLE.test(words.slice(end)))
    )
      continue;
    // “Split it into goals and owners” doesn't mean the section “Goals”.
    const isWord = isLatin && !/\s/.test(title) && own[0] !== title;
    const kind = '(?:section|chapter|clause|article|part|heading)s?';
    const around = new RegExp(`\\b${kind}\\W+$|^\\W+${kind}\\b`, 'i');
    if (
      isWord &&
      !around.test(words.slice(0, own.index)) &&
      !around.test(words.slice(own.index + own[0].length))
    )
      continue;
    add(own.index, own[0], [sectionAt(paragraphs, at)]);
  }
  for (const { 0: all, index } of words.matchAll(
    /“[^”]+”|"[^"]+"|「[^」]+」|『[^』]+』|‘[^’]{2,}’/g,
  )) {
    const quoted = all.slice(1, -1).trim();
    const own = quoted.toLowerCase();
    const at = paragraphs.flatMap(({ text }, i) =>
      text.toLowerCase().includes(own) ? [i + 1] : [],
    );
    if (own) add(index, quoted, at.map(single));
  }
  return found.sort((a, b) => a.place - b.place).map(({ place: _, ...one }) => one);
}

/** The paragraphs that an answer names, such as ¶12 or ¶12–¶15, and where. */
export function paragraphsNamed(words: string): { at: number; text: string; place: Stretch }[] {
  return [...words.matchAll(/¶\s*(\d+)(?:\s*[-–—~～]\s*¶?\s*(\d+))?/g)].flatMap(
    ({ 0: text, 1: from, 2: to = from, index }) =>
      Number(from) > 0 ? [{ at: index, text, place: { from: Number(from), to: Number(to) } }] : [],
  );
}

const LABELS: Record<Noticed['kind'], string> = {
  repeated: 'WORDS TWICE',
  spaces: 'STRAY SPACES',
  punctuation: 'PUNCTUATION',
  slip: 'MISSPELLED',
  open: 'NOTHING CLOSES',
  blank: 'STILL TO BE FILLED IN',
  spellings: 'SEVERAL SPELLINGS',
  dates: 'DATES IN SEVERAL FORMS',
  quotes: 'QUOTES OF TWO KINDS',
  headings: 'MEANT AS HEADINGS, BUT PLAIN TEXT',
  levels: 'A HEADING LEVEL IS LEFT OUT',
  uneven: 'HEADINGS COUNTED TOGETHER AT DIFFERENT LEVELS',
  numbers: 'NUMBERS OUT OF ORDER',
  dashes: 'LISTS TYPED BY HAND',
  looks: 'LOOKS UNLIKE THE OTHERS',
  empty: 'EMPTY PARAGRAPHS',
};
/** What was noticed, a line for each kind, or only for some of them. */
export function tellNoticed(
  { noticed }: Pick<DocRead, 'noticed'>,
  only?: Noticed['kind'][],
): string {
  const kinds = [...new Set(noticed.map(({ kind }) => kind))].filter(
    (kind) => !only || only.includes(kind),
  );
  return kinds
    .map((kind) => {
      const own = noticed.filter((one) => one.kind === kind).slice(0, 12);
      const lines = own.map(
        ({ at, words }) => placesOf(at) + (words.length ? ` (${words.join(', ')})` : ''),
      );
      return `${LABELS[kind]}: ${lines.join('; ')}`;
    })
    .join('\n');
}
