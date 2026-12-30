// Other words within paragraphs: some, a whole paragraph, a term everywhere, and what is only
// a matter of form.
import { applyEdits, editsBetween } from '../../document/edits';
import {
  asHeadings,
  headingNumbers,
  levelsOf,
  typedLists,
  withoutSign,
} from '../../document/noticed';
import { replaceTerm } from '../../document/terms';
import { TIDY_KINDS, tidied, type TidyKind } from '../../document/tidy';
import type { Edit, Part, Step } from '../../document/types';
import { blocksOf, type Block } from '../../document/blocks';
import {
  forReaders,
  outside,
  paragraphsIn,
  quoted,
  Refusal,
  refuse,
  same,
  sectionIn,
  stretchesOf,
  textIn,
  type Change,
  type Desk,
  type Fields,
  type TextChange,
  type WordsKind,
} from './desk';
import { alike } from './ops-looks';
import { put, takeOut } from './ops-parts';
import { isBetween } from './apart';
import { rewriteTables } from './ops-written';
import { isUsual } from './slips';
import { likeParagraph, styled } from './styles';

type Words = Extract<Change, { kind: 'words' }>;

/** A text in which a model’s way to write quotes, dashes and spaces is the same as Word’s. */
function plain(text: string): { text: string; at: number[] } {
  const all: string[] = [];
  const at: number[] = [];
  for (let i = 0; i < text.length; i++) {
    const one = text[i]
      .replace(/[“”„«»]/, '"')
      .replace(/[‘’‚`´]/, "'")
      .replace(/[‐‑–—−]/, '-')
      .replace(/[\s\u00a0\u3000]/, ' ');
    if (one === ' ' && all[all.length - 1] === ' ') continue;
    all.push(one);
    at.push(i);
  }
  return { text: all.join(''), at: [...at, text.length] };
}
/** Where words are in a text, however their quotes and spaces are written. */
export function whereIn(text: string, words: string): { from: number; to: number }[] {
  const find = (all: string, own: string) => {
    const found: number[] = [];
    for (let i = all.indexOf(own); own && i >= 0; i = all.indexOf(own, i + own.length))
      found.push(i);
    return found;
  };
  const exact = find(text, words);
  if (exact.length) return exact.map((from) => ({ from, to: from + words.length }));
  const [all, own] = [plain(text), plain(words).text.trim()];
  const loose = find(all.text, own);
  const any = loose.length ? loose : find(all.text.toLowerCase(), own.toLowerCase());
  return any.map((from) => ({ from: all.at[from], to: all.at[from + own.length - 1] + 1 }));
}

/** Words that a model marks as bold, without the marks, unless such marks are in the text itself. */
function unmarked(
  text: string,
  was: string,
): { text: string; bold: { from: number; to: number }[] } {
  if (was.includes('**') || !/\*\*[^*\s](?:[^*]*[^*\s])?\*\*/.test(text)) return { text, bold: [] };
  const bold: { from: number; to: number }[] = [];
  let now = '';
  text.split(/\*\*([^*\s](?:[^*]*[^*\s])?)\*\*/).forEach((part, i) => {
    if (i % 2) bold.push({ from: now.length, to: now.length + part.length });
    now += part;
  });
  return { text: now, bold };
}

interface NewText {
  at: number;
  now: string;
  /** Only these edits, where that isn’t all that differs. */
  edits?: Edit[];
}
/**
 * Other words for paragraphs, as steps. Nothing for those that read like that already, and those in
 * which words only become bold are a change of their own.
 */
export function wordsOf(
  { draft }: Desk,
  texts: NewText[],
): { texts: TextChange[]; steps: Step[]; bold: Change[] } {
  const changed: TextChange[] = [];
  const steps: Step[] = [];
  const others: Step[] = [];
  const named: string[] = [];
  for (const { at, now: wanted, edits: given } of texts) {
    const { text: was, look } = draft.paragraphs[at - 1];
    const { text: now, bold } = unmarked(wanted, was);
    const edits = given ?? editsBetween(was, now);
    if (edits.length) {
      steps.push(...draft.make({ do: 'words', at, was, edits }));
      changed.push({ id: draft.ids[at - 1], was, now });
    }
    if (look.bold) continue;
    // Bold words that were there may be bold already.
    const own =
      look.bold === undefined
        ? bold.filter((one) => !was.includes(now.slice(one.from, one.to)))
        : bold;
    for (const part of own) {
      const isWhole = part.from === 0 && part.to === now.length;
      if (!edits.length && !isWhole) named.push(now.slice(part.from, part.to));
      (edits.length ? steps : others).push(
        ...draft.make({ do: 'dress', at, was: now, part, look: { bold: true } }),
      );
    }
  }
  const ids = [...new Set(others.flatMap((one) => ('at' in one ? [draft.ids[one.at - 1]] : [])))];
  const bold: Change[] = others.length
    ? [
        {
          ...{ kind: 'dress', look: { bold: true }, ids, texts: [], steps: others },
          // Words of several paragraphs can’t be told in a line.
          ...(named.length === others.length &&
            ids.length === 1 && { words: named.join(', '), count: named.length }),
        },
      ]
    : [];
  return { texts: changed, steps, bold };
}
function changeOf(
  desk: Desk,
  texts: NewText[],
  what: WordsKind,
  more: Partial<Words> = {},
): Change[] {
  const { texts: changed, steps, bold } = wordsOf(desk, texts);
  if (!steps.length && !bold.length) same();
  const ids = changed.map(({ id }) => id);
  return [
    ...(steps.length
      ? [{ kind: 'words' as const, what, ids, texts: changed, steps, ...more }]
      : []),
    ...bold,
  ];
}

const reads = (text: string) => `It reads: ${quoted(text, 300)}`;
/** Some words of a paragraph for others. */
export function edit(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const { paragraphs } = draft;
  const find =
    textIn(one.find ?? one.old ?? one.from) ?? refuse('say in find which words are to change');
  const given = textIn(one.with ?? one.to ?? one.new ?? one.replace ?? one.text);
  const now = forReaders(given ?? refuse('say in with what is to be there instead'), desk);
  if (!find.trim())
    refuse('find is empty. To add a paragraph use insert, to write one anew rewrite');
  const named = paragraphsIn(one.p, desk);
  /** The words as they are in a paragraph. A model may take the marks of the listing along. */
  const sought = (at: number): { find: string; now: string } | undefined => {
    const { text } = paragraphs[at - 1];
    if (whereIn(text, find).length) return { find, now };
    const own = withoutMarks(find, desk, at);
    return own !== find && own.trim() && whereIn(text, own).length
      ? { find: own, now: withoutMarks(now, desk, at) }
      : undefined;
  };
  const having = (numbers: number[]) => numbers.filter((at) => sought(at));
  let places = named && having(named);
  if (!places?.length) {
    // The number may be wrong where the words are right.
    const all = having(paragraphs.map((_, i) => i + 1));
    if (!all.length || (named && all.length > 1)) {
      if (!named) refuse(`${quoted(find)} is nowhere in the document`);
      const [first] = named!;
      refuse(
        `${draft.shown(first)} doesn’t have ${quoted(find)}. ${reads(paragraphs[first - 1].text)}`,
      );
    }
    if (all.length > 1)
      refuse(
        `${quoted(find)} is in ${all
          .slice(0, 8)
          .map((at) => draft.shown(at))
          .join(', ')}. Say in p which one, or use replace`,
      );
    places = all;
  }
  return changeOf(
    desk,
    places.map((at) => {
      const { text } = paragraphs[at - 1];
      const { find: words, now: others } = sought(at)!;
      const own = whereIn(text, words);
      const allowed = own.filter(({ from, to }) => draft.allows(at, from, to));
      if (!allowed.length) outside();
      if (allowed.length > 1 && one.all !== true)
        refuse(
          `${quoted(find)} is ${allowed.length} times in ${draft.shown(at)}. Give more of the words around it, or "all":true`,
        );
      const edited = applyEdits(
        text,
        allowed.map((part) => ({ ...part, text: others })),
      );
      // A model may write again what is there right before or behind.
      const isClean = tidied(text, ['repeated']) === text;
      return { at, now: isClean ? tidied(edited, ['repeated']) : edited };
    }),
    'edit',
  );
}

/** What the listing puts before a paragraph, which isn’t in it. */
export function withoutMarks(line: string, desk: Desk, at: number): string {
  const { level, item, key, text } = desk.draft.paragraphs[at - 1];
  const own = line.replace(/^\s*¶\d+\s+/, '');
  // A heading that is only bold text is shown so.
  const [, bold] = (!text.includes('**') && /^\*\*(.+)\*\*$/.exec(own.trim())) || [];
  if (bold && levelsOf(desk.draft.paragraphs)[at - 1]) return bold;
  if (level || key === 'title' || key === 'subtitle') return own.replace(/^#{1,9}\s+/, '');
  return item ? own.replace(/^\s*(?:[-*•◦▪]|\d{1,3}[.)]|[a-z][.)])\s+/, '') : own;
}
/** New text without slips of form: no reason to ask the model once more. */
export function neat(parts: Part[], desk: Desk): Part[] {
  const text = parts.map((part) => part.text).join('');
  const kinds = (['repeated', 'punctuation', 'spaces'] as const).filter(
    (kind) => !isUsual(desk.draft.read.info.paragraphs, kind),
  );
  const now = tidied(text, kinds);
  if (now === text) return parts;
  const own = parts.map((part) => ({ ...part }));
  for (const { from, to, text: words } of editsBetween(text, now, { fine: true }).reverse()) {
    let at = 0;
    let isWritten = false;
    for (const part of own) {
      const { length } = part.text;
      const [start, end] = [Math.max(from, at) - at, Math.min(to, at + length) - at];
      // What is new goes with what it takes the place of, or with what it follows.
      const isHere: boolean =
        !isWritten && from >= at && (to > from ? from < at + length : from <= at + length);
      if (isHere || start < end) {
        const cut = Math.max(start, end);
        part.text = part.text.slice(0, start) + (isHere ? words : '') + part.text.slice(cut);
        isWritten ||= isHere;
      }
      at += length;
    }
  }
  return own.filter((part) => part.text);
}
/** What an item of a list begins with in Markdown. */
const SIGN = /^\s*(?:[-*•]|\d{1,2}[.)])\s+(?=\S)/;
/**
 * Notes that become minutes, or a paragraph that ends with a table: no line for each of the
 * paragraphs, but another text in their place.
 */
function inOtherForm(desk: Desk, places: number[], blocks: Block[]): Change[] | undefined {
  const { draft } = desk;
  const { paragraphs } = draft;
  const levels = levelsOf(paragraphs);
  const isHead = (at?: number) =>
    at !== undefined && (levels[at - 1] > 0 || /title/.test(paragraphs[at - 1].key ?? ''));
  const hasTable = blocks.some(({ kind }) => kind === 'table');
  const isOther = blocks.some(
    (block, i) => block.kind === 'paragraph' && block.role === 'heading' && !isHead(places[i]),
  );
  const [first, ...rest] = blocks;
  if (places.length === 1) {
    if (!hasTable || first.kind === 'table') return undefined;
    // Its first line stays in its place, and the others come after it.
    const [at] = places;
    const id = draft.ids[at - 1];
    const line = first.parts.map((part) => part.text).join('');
    const { texts, steps, bold } = wordsOf(desk, [{ at, now: line }]);
    const { added } = put(desk, rest, { at: draft.numberOf(id), side: 'after' });
    return [
      ...(steps.length
        ? [{ kind: 'words' as const, what: 'rewrite' as const, ids: [id], texts, steps }]
        : []),
      ...bold,
      added,
    ];
  }
  if (!hasTable && !isOther) return undefined;
  const ids = places.map((at) => draft.ids[at - 1]);
  const { added } = put(desk, blocks, { at: places[places.length - 1], side: 'after' });
  return [
    added,
    removal(
      desk,
      ids.map((id) => draft.numberOf(id)),
    ),
  ];
}
/** A new text for a paragraph, or a line for each of several. */
export function rewrite(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const given =
    textIn(one.text ?? one.with ?? one.to ?? one.new) ?? refuse('say in text how it is to read');
  // Before a line it is the number of the paragraph that the line is for.
  const text = forReaders(given.replace(/^\s*¶\d+\s+/gm, ''), desk);
  const named = paragraphsIn(one.p, desk) ?? refuse('say which paragraph, such as "p":12');
  if (named.some((at) => draft.paragraphs[at - 1].cell)) return rewriteTables(desk, named, text);
  // Empty paragraphs between those that are meant stay as they are.
  const filled = named.filter((at) => draft.paragraphs[at - 1].text.trim());
  const places = filled.length ? filled : named;
  const lines = text.split(/\n+/).filter((line) => line.trim());
  if (!lines.length) refuse('text is empty. To take a paragraph out use delete');
  if (!places.every((at) => draft.allows(at))) {
    const [at] = places;
    const part = draft.partOf(at);
    if (places.length > 1 || !part || lines.length > 1) outside();
    // Only some words of it are selected: the new text is for them, or for all of it.
    const { text: was } = draft.paragraphs[at - 1];
    const now = lines[0].trim();
    const [before, after] = [was.slice(0, part!.from), was.slice(part!.to)];
    const whole = now.startsWith(before) && now.endsWith(after) ? now : before + now + after;
    return changeOf(desk, [{ at, now: whole }], 'rewrite');
  }
  const blocks = blocksOf(text);
  const other = inOtherForm(desk, places, blocks);
  if (other) return other;
  const changes: Change[] = [];
  // What is written there comes next already: all texts of an answer are one paragraph too early.
  const [end] = places.slice(-1);
  const next = draft.paragraphs[end];
  const last = lines.length === places.length ? lines[lines.length - 1].trim() : '';
  const isThere = last.length > 3 && next && !next.cell && next.text.trim() === last;
  if (isThere && places.length === 1 && draft.paragraphs[end - 1].text.trim() !== last)
    return [removal(desk, places)];
  const both = places.slice(0, lines.length);
  // Written as a list, it is to be one, unless its signs are typed there.
  const isTyped = both.some((at) => {
    const { text: was, item, level } = draft.paragraphs[at - 1];
    return item || level || SIGN.test(was);
  });
  const isList = !isTyped && lines.length > 1 && lines.every((line) => SIGN.test(line));
  const { texts, steps, bold } = wordsOf(
    desk,
    both.map((at, i) => ({
      at,
      now: neat(
        [{ text: (isList ? lines[i].replace(SIGN, '') : withoutMarks(lines[i], desk, at)).trim() }],
        desk,
      )
        .map((part) => part.text)
        .join(''),
    })),
  );
  if (steps.length)
    changes.push({ kind: 'words', what: 'rewrite', ids: texts.map(({ id }) => id), texts, steps });
  changes.push(...bold);
  // Before the others are added: those go on with the list.
  if (isList) changes.push(listed(desk, both, /^\s*[-*•]/.test(lines[0]) ? 'bullets' : 'numbers'));
  const more = lines.slice(places.length);
  if (more.length) {
    const at = both[both.length - 1];
    const { text: was, level, key, item } = draft.paragraphs[at - 1];
    // After a heading comes text.
    const isHead = Boolean(level) || key === 'title' || key === 'subtitle';
    const paragraphs = more.map((line) => {
      const [block] = blocksOf(line);
      const plainText = withoutMarks(line, desk, at).trim();
      if (block?.kind !== 'paragraph') return likeParagraph(draft, at, [{ text: plainText }]);
      const isOther = isHead || block.role === 'heading' || (block.role === 'item' && !item);
      const own = { ...block, parts: neat(block.parts, desk) };
      return isOther ? styled(draft, own, at) : likeParagraph(draft, at, own.parts);
    });
    const own = draft.make({ do: 'add', at, side: 'after', was, paragraphs });
    const ids = draft.ids.slice(at, at + paragraphs.length);
    changes.push({ kind: 'add', ids, made: paragraphs, steps: own });
  }
  const others = places.slice(lines.length);
  if (others.length) changes.push(removal(desk, others));
  return changes.length ? changes : same();
}

/** Takes paragraphs out that are in no table. */
export function removal(desk: Desk, places: number[], more: { empty?: boolean } = {}): Change {
  const { draft } = desk;
  const [ids, texts] = [draft.ids, draft.paragraphs.map(({ text }) => text)];
  const steps = takeOut(draft, places);
  return {
    ...{ kind: 'remove', steps, ...more },
    ids: places.map((at) => ids[at - 1]),
    texts: places.map((at) => texts[at - 1]),
  };
}

/** One term in the place of another, wherever it is. */
export function replace(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const terms = [one.find ?? one.old ?? one.from]
    .flat()
    .flatMap((term) => textIn(term)?.trim() || []);
  if (!terms.length) refuse('say in find what is to go');
  const now =
    textIn(one.with ?? one.to ?? one.new ?? one.replace) ??
    refuse('say in with what is to be there instead');
  const except = [one.except ?? []].flat().map(String);
  const within = one.section !== undefined ? sectionIn(one.section, desk) : undefined;
  const named = paragraphsIn(one.in ?? one.p, desk);
  const places = draft.paragraphs.flatMap(({ key }, i) => {
    const at = i + 1;
    const isMeant =
      (!named || named.includes(at)) && (!within || (at >= within.from && at <= within.to));
    return isMeant && key !== 'contents' ? [at] : [];
  });
  let count = 0;
  let beyond = false;
  const texts = places.flatMap((at): NewText[] => {
    const { text: was } = draft.paragraphs[at - 1];
    // One after the other, so that each sees what is left; the longest first.
    const wanted = [...terms]
      .sort((a, b) => b.length - a.length)
      .reduce(
        (text, find) =>
          replaceTerm(text, {
            find,
            now,
            except,
            exactly: one.exactly === true || one.case === true,
          }).text,
        was,
      );
    if (wanted === was) return [];
    const edits = editsBetween(was, wanted, { fine: true });
    const allowed = edits.filter(({ from, to }) => draft.allows(at, from, to));
    if (allowed.length < edits.length) beyond = true;
    count += terms.reduce(
      (sum, find) =>
        sum +
        replaceTerm(was, { find, now, except, exactly: one.exactly === true || one.case === true })
          .count,
      0,
    );
    return allowed.length ? [{ at, now: applyEdits(was, allowed), edits: allowed }] : [];
  });
  if (!texts.length) {
    if (beyond) outside();
    const isThere = draft.paragraphs.some(({ text }) => text.includes(now));
    const where = named || within ? 'in none of these paragraphs' : 'nowhere in the document';
    // Another operation, or somebody before, may have done it.
    if (isThere && terms.every((find) => find.toLowerCase() === now.toLowerCase())) same();
    refuse(`${terms.map((find) => quoted(find)).join(' and ')} is ${where}`);
  }
  return changeOf(desk, texts, 'replace', {
    term: { from: terms.join(' / '), to: now, count },
  });
}

/** Other names for what can be tidied: “empty paragraphs”, “double spaces”. */
const TIDY: [RegExp, string][] = [
  [/empty|blank|空白?[行段]/i, 'empty'],
  [/repeat|duplicat|doubled|重复/i, 'repeated'],
  [/punctuat|标点/i, 'punctuation'],
  [/typo|slip|spell|错别?字|拼写/i, 'slips'],
  [/quot|引号/i, 'quotes'],
  [/list|bullet|列表|项目符号/i, 'lists'],
  [/space|空格/i, 'spaces'],
  [/font|look|format|size|字体|字号|格式/i, 'looks'],
];
/** Quotes of one kind: that of most of them. */
function withQuotes(texts: string[]): (text: string) => string {
  const count = (sign: RegExp) =>
    texts.reduce((sum, text) => sum + (text.match(sign)?.length ?? 0), 0);
  const curly = count(/[“”]/g) >= count(/"/g);
  return (text) =>
    curly
      ? text.replace(/(^|[\s([{（【—–-])"/g, '$1“').replace(/"/g, '”')
      : text.replace(/[“”]/g, '"');
}
/** What is only a matter of form, in every paragraph. */
export function tidy(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const named = paragraphsIn(one.p, desk) ?? draft.paragraphs.map((_, i) => i + 1);
  const places = named.filter(
    (at) => draft.allows(at) && draft.paragraphs[at - 1].key !== 'contents',
  );
  if (named.length && !places.length) outside();
  const wanted =
    one.do === undefined
      ? [...TIDY_KINDS, 'empty']
      : [one.do]
          .flat()
          .flatMap((kinds) => String(kinds).split(/\s*(?:[,，、;；]|\band\b|和)\s*/))
          .filter(Boolean)
          .map((kind) => TIDY.find(([names]) => names.test(kind))?.[1] ?? kind);
  const known = [...TIDY_KINDS, 'empty', 'quotes', 'lists', 'looks'];
  const strange = wanted.find((kind) => !known.includes(kind));
  if (strange) refuse(`do can’t be “${strange}”. There are ${known.join(', ')}`);
  const kinds = wanted.filter((kind): kind is TidyKind =>
    (TIDY_KINDS as readonly string[]).includes(kind),
  );
  const quotes = wanted.includes('quotes')
    ? withQuotes(draft.paragraphs.map(({ text }) => text))
    : (text: string) => text;
  const { texts, steps } = wordsOf(
    desk,
    places.map((at) => ({ at, now: quotes(tidied(draft.paragraphs[at - 1].text, kinds)) })),
  );
  const changes: Change[] = steps.length
    ? [{ kind: 'words', what: 'tidy', ids: texts.map(({ id }) => id), texts, steps }]
    : [];
  if (wanted.includes('lists'))
    for (const list of typedLists(draft.paragraphs))
      if (list.every((at) => places.includes(at))) changes.push(listed(desk, list));
  if (wanted.includes('looks')) {
    try {
      changes.push(alike(desk, { p: one.p, like: 'most' }));
    } catch (error) {
      if (!(error instanceof Refusal && error.kind === 'same')) throw error;
    }
  }
  if (wanted.includes('empty')) {
    const all = places.filter(
      (at) =>
        !draft.paragraphs[at - 1].text.trim() &&
        !draft.paragraphs[at - 1].cell &&
        at < draft.paragraphs.length,
    );
    // One of them has to stay between two tables.
    const needed = stretchesOf(all).flatMap(({ from, to }) =>
      isBetween(draft, from, to) ? [from] : [],
    );
    const empty = all.filter((at) => !needed.includes(at));
    if (empty.length) changes.push(removal(desk, empty, { empty: true }));
  }
  return changes.length ? changes : same();
}
/** A list that is typed as one of Word’s. */
export function listed(
  desk: Desk,
  places: number[],
  kind?: 'bullets' | 'numbers' | 'none',
  depth = 0,
): Change {
  const { draft } = desk;
  const ids = places.map((at) => draft.ids[at - 1]);
  const own =
    kind ?? (/^\s*[-*•·●▪◦‣–—]/.test(draft.paragraphs[places[0] - 1].text) ? 'bullets' : 'numbers');
  const ordered = own === 'numbers';
  const { texts, steps } = wordsOf(
    desk,
    places.map((at) => ({ at, now: withoutSign(draft.paragraphs[at - 1].text) })),
  );
  places.forEach((at, i) => {
    const { text: was, item } = draft.paragraphs[at - 1];
    if (own === 'none' ? !item : item?.ordered === ordered && item.depth === depth) return;
    const first = i === 0 || places[i - 1] !== at - 1;
    const wanted = own === 'none' ? null : { depth, ordered, ...(first && { first }) };
    steps.push(...draft.make({ do: 'dress', at, was, item: wanted }));
  });
  if (!steps.length) same();
  return { kind: 'dress', list: own, ids, texts, steps };
}

/** Typed numbers of headings and clauses in order. */
export function renumber(desk: Desk): Change[] {
  const { draft } = desk;
  const texts = [...headingNumbers(asHeadings(draft.paragraphs))].map(([at, one]) => ({
    ...{ at, edits: [one] },
    now: applyEdits(draft.paragraphs[at - 1].text, [one]),
  }));
  const allowed = texts.filter(({ at }) => draft.allows(at));
  if (texts.length && !allowed.length) outside();
  return changeOf(desk, allowed, 'renumber');
}
