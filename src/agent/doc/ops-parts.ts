// Paragraphs that come, go and move.
import { applyEdits } from '../../document/edits';
import { blocksOf, type Block } from '../../document/blocks';
import { asHeadings, headingNumbers, isShort, levelsOf } from '../../document/noticed';
import type { NewParagraph, Side, Step, StyleName } from '../../document/types';
import { BLANK, isBetween, keepApart } from './apart';
import {
  forReaders,
  outside,
  paragraphNamed,
  paragraphsIn,
  refuse,
  same,
  sectionIn,
  shownLast,
  stretchesOf,
  stretchNamed,
  tableIn,
  textIn,
  type Change,
  type Desk,
  type Draft,
  type Fields,
} from './desk';
import { neat, wordsOf } from './ops-words';
import { titleEnd, topLevel } from './read';
import { styled, styleNamed } from './styles';

const plain = (text: string) =>
  text
    .toLowerCase()
    .replace(/[\s.:：。*#]+/g, ' ')
    .trim();
/** The last paragraph of the table that one is in, or the first one. */
function edgeOfTable({ paragraphs }: Draft, at: number, side: Side): number {
  const table = paragraphs[at - 1].cell?.table;
  let own = at;
  const by = side === 'after' ? 1 : -1;
  while (table && paragraphs[own - 1 + by]?.cell?.table === table) own += by;
  return own;
}

interface Place {
  at: number;
  side: Side;
}
/** Where an operation puts something: beside a paragraph, under a section, at one of the ends. */
function placeIn(one: Fields, desk: Desk, fallback?: Place): Place {
  const { draft } = desk;
  const last = draft.paragraphs.length;
  const word = (value: unknown) => (typeof value === 'string' ? value.trim().toLowerCase() : '');
  const isStart =
    ['start', 'top', 'beginning', '开头', '最前'].includes(word(one.at)) ||
    word(one.before) === 'start';
  const isEnd =
    ['end', 'bottom', '结尾', '末尾', '最后'].includes(word(one.at)) || word(one.after) === 'end';
  if (isStart) return { at: 1, side: 'before' };
  // The last paragraph is mostly an empty one, and stays the last.
  if (isEnd) return { at: last, side: draft.paragraphs[last - 1].text.trim() ? 'after' : 'before' };
  /** A paragraph is called by its number, or by its words. */
  const isNamed = (value: unknown): value is string =>
    typeof value === 'string' && (!/\d/.test(value) || isCalled(value, desk));
  const edge = ({ at, side }: Place): Place => ({ at: edgeOfTable(draft, at, side), side });
  if (one.after !== undefined) {
    if (isNamed(one.after)) return edge({ at: stretchNamed(one.after, desk).to, side: 'after' });
    if (Number(one.after) === 0) return { at: 1, side: 'before' };
    return edge(draft.beside(shownLast(one.after, desk), 'after'));
  }
  if (one.before !== undefined) {
    if (isNamed(one.before))
      return edge({ at: stretchNamed(one.before, desk).from, side: 'before' });
    const [first] = [one.before].flat();
    return edge(draft.beside(Number(/\d+/.exec(String(first))?.[0] ?? NaN), 'before'));
  }
  return fallback ?? refuse('say where: "after":12, "before":12 or "at":"end"');
}
/** Whether something that has a number in it is the words of a paragraph: “Hausmann & Co. 24”. */
const isCalled = (value: string, desk: Desk) =>
  !/^\s*(?:¶|p|paragraph)?\s*\d+(?:\s*(?:-|–|—|~|to)\s*¶?\s*\d+)?\s*$|¶\s*\d/i.test(value) &&
  paragraphNamed(value, desk) > 0;

/** Where the selection ends by now, and whether it is only a cursor. */
function cursorIn(draft: Draft): { at: number; isEmpty: boolean } | undefined {
  const { selected } = draft.read.info;
  const at = selected && draft.numberOf(`p${selected.to.at}`);
  if (!at) return undefined;
  const { from, to } = selected;
  return { at, isEmpty: from.at === to.at && from.offset === to.offset };
}

const wordsOfBlock = (block: Block) =>
  block.kind === 'table' ? '' : block.parts.map(({ text }) => text).join('');
/** One line may stand above the title, such as “Draft”. */
const A_LINE = 60;
/** Text that is to be at the top comes behind the title. */
function belowTitle(place: Place, blocks: Block[], { draft }: Desk): Place {
  if (place.side !== 'before' || place.at !== 1) return place;
  const end = titleEnd(draft.paragraphs);
  const isLine = blocks.length === 1 && wordsOfBlock(blocks[0]).length <= A_LINE;
  return end && !isLine ? { at: end, side: 'after' } : place;
}
/** How a letter begins, and what stands above its text. */
const LETTER = /^(?:dear|hello|hi|to|from|date|subject|re)\b|^(?:尊敬|亲爱|各位|致|主题|日期)/i;
/**
 * A short line above a text that is a section of its own is the heading of it, also where a model
 * doesn’t say so.
 */
function headed(blocks: Block[], { at, side }: Place, { draft }: Desk): Block[] {
  const { paragraphs } = draft;
  const [first, second] = blocks;
  if (!second || first.kind === 'table' || first.role !== 'body') return blocks;
  const levels = levelsOf(paragraphs);
  const isStyled = levels.some(Boolean) || paragraphs.some(({ key }) => key === 'title');
  const own = wordsOfBlock(first).trim();
  const leads =
    second.kind === 'table' ||
    second.role === 'item' ||
    (second.role === 'body' && wordsOfBlock(second).length > Math.max(A_LINE, own.length * 1.5));
  if (!isStyled || !leads || !isShort(own) || LETTER.test(own)) return blocks;
  const before = side === 'after' ? at : at - 1;
  const rest = paragraphs.slice(before).findIndex(({ text }) => text.trim());
  const next = rest < 0 ? undefined : levels[before + rest];
  // Below the title, before another section or at the end.
  if (before > titleEnd(paragraphs) && next === 0) return blocks;
  const parts = first.parts.map(({ look, ...part }) => {
    const { bold: _, ...others } = look ?? {};
    return { ...part, ...(Object.keys(others).length && { look: others }) };
  });
  return [
    { ...first, role: 'heading', level: next || topLevel(levels), parts },
    ...blocks.slice(1),
  ];
}
/** A text that is long enough to tell it from others. */
const LONG = 30;
/** Refuses text that is there already: after a look at the result a model may write it once more. */
function onlyNew(blocks: Block[], { draft, goes }: Desk) {
  const inOne = (rows: string[][]) => rows.flat().join(' ').replace(/\s+/g, ' ').trim();
  const texts = blocks.map((block) =>
    block.kind === 'table' ? inOne(block.rows) : block.parts.map(({ text }) => text).join(''),
  );
  const count = (all: string[]) => all.reduce((sum, { length }) => sum + length, 0);
  /** The first cell of each table, by all that is in it. */
  const tables = new Map(
    draft.tables.map((_, i) => [
      inOne(draft.tableTexts(i + 1)),
      draft.paragraphs.findIndex(({ cell }) => cell?.table === i + 1) + 1,
    ]),
  );
  // What is deleted in the same answer moves.
  const stays = (at: number) => !goes?.has(draft.ids[at - 1]);
  const at = (text: string) => {
    const table = tables.get(text);
    if (table && stays(table)) return table;
    const isIt = ({ text: own }: { text: string }, i: number) =>
      own.trim() === text.trim() && stays(i + 1);
    return text.length < LONG ? 0 : draft.paragraphs.findIndex(isIt) + 1;
  };
  const there = texts.filter(at);
  if (!there.length || count(there) * 2 < count(texts)) return;
  if (there.length === texts.length) same();
  refuse(
    `most of this is there already, at ${draft.shown(at(there[0]))}. To change it use rewrite or edit, to move it move. If it is to be there twice, add "again":true`,
  );
}

/** A number without a word behind it: a model that means to number headings anew. */
const ONLY_NUMBER =
  /^(?:\d{1,2}(?:\.\d{1,2})*[.)、．]|第?[一二三四五六七八九十]{1,3}[、.．章节条篇部]|[（(][一二三四五六七八九十\d]{1,3}[）)])$/;
const isHeading = (block: Block) => block.kind === 'paragraph' && block.role === 'heading';
/** New paragraphs and tables, from Markdown. */
export function insert(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const given =
    textIn(one.text ?? one.content ?? one.with) ??
    refuse('say in text what is to be new, in Markdown');
  let blocks = blocksOf(forReaders(given, desk));
  if (!blocks.length && !ONLY_NUMBER.test(given.trim())) refuse('text is empty');
  const isRow = (block: Block) =>
    block.kind === 'paragraph' &&
    /^\s*\|.*\|\s*$/.test(block.parts.map(({ text }) => text).join(''));
  if (blocks.some(isRow))
    refuse(
      'this is no table: its lines have to follow each other, with | --- | under the first. For a column or a row of a table that is there use columns or rows',
    );
  const number = [given, ...blocks.map((block) => (isHeading(block) ? wordsOfBlock(block) : ''))]
    .map((words) => words.replace(/^\s*#+\s*/, '').trim())
    .find((words) => ONLY_NUMBER.test(words));
  if (number) refuse(`“${number}” is only a number. renumber puts typed numbers in order`);
  if (one.again !== true) onlyNew(blocks, desk);
  const cursor = cursorIn(draft);
  const named = one.section !== undefined && one.after === undefined && one.before === undefined;
  const own = named
    ? { at: sectionIn(one.section, desk).to, side: 'after' as const }
    : belowTitle(placeIn(one, desk, cursor && { at: cursor.at, side: 'after' }), blocks, desk);
  blocks = headed(blocks, own, desk);
  let { at, side } = own;
  if (!draft.touches(at)) outside();
  const anchor = draft.ids[at - 1];
  const beside = draft.paragraphs[at - 1];
  // A model likes to say the heading once more that its text goes under.
  const [first] = blocks;
  if (
    side === 'after' &&
    levelsOf(draft.paragraphs)[at - 1] &&
    first.kind === 'paragraph' &&
    blocks.length > 1
  )
    if (
      first.role === 'heading' &&
      plain(first.parts.map((part) => part.text).join('')) === plain(beside.text)
    )
      blocks = blocks.slice(1);
  // What was put there before comes first.
  const tail = side === 'after' ? draft.tails.get(anchor) : undefined;
  if (tail && draft.numberOf(tail)) at = edgeOfTable(draft, draft.numberOf(tail), 'after');
  // New text takes the place of an empty paragraph that the cursor is in.
  const goes =
    side === 'after' && !beside.text.trim() && !beside.cell && at < draft.paragraphs.length
      ? cursor?.isEmpty && cursor.at === at
      : false;

  // A style that is named is for a single paragraph: a title, a quote.
  const style = one.style && blocks.length === 1 ? styleNamed(String(one.style), draft) : undefined;
  const { added, numbered } = put(desk, blocks, { at, side }, style);
  const { steps, ids } = added;
  if (own.side === 'after') draft.tails.set(anchor, ids[ids.length - 1]);
  const empty = draft.numberOf(anchor);
  if (goes && !isBetween(draft, empty, empty)) {
    steps.push(...draft.make({ do: 'remove', at: empty, was: [draft.paragraphs[empty - 1].text] }));
  }
  return numbered ? [added, ...inOrder(desk)] : [added];
}
/** Writes blocks beside a paragraph, one after the other. */
export function put(
  desk: Desk,
  blocks: Block[],
  place: Place,
  style?: StyleName,
): { added: Extract<Change, { kind: 'add' }>; numbered: boolean } {
  const { draft } = desk;
  const steps: Step[] = [];
  const groups = grouped(blocks);
  const own = groups.map(() => ({ ids: [] as string[], made: [] as Made[] }));
  /** Writes one of them, and says where the next one goes. */
  const write = (group: Group, { at, side }: Place, into?: (typeof own)[number]): Place => {
    const { text: was } = draft.paragraphs[at - 1];
    const before = side === 'after' ? at : at - 1;
    let count: number;
    if (group.kind === 'table') {
      const { rows } = group;
      steps.push(...draft.make({ do: 'addTable', at, side, was, rows }));
      count = rows.length * rows[0].length;
      into?.made.push({ rows });
    } else {
      const paragraphs: NewParagraph[] = group.blocks.map((block) => {
        const one = styled(draft, { ...block, parts: neat(block.parts, desk) }, before);
        return style ? { parts: one.parts, style } : one;
      });
      steps.push(...draft.make({ do: 'add', at, side, was, paragraphs }));
      count = paragraphs.length;
      into?.made.push(...paragraphs);
    }
    into?.ids.push(...draft.ids.slice(before, before + count));
    return { at: before + count, side: 'after' };
  };
  /** An empty paragraph, and where it is. */
  const blank = ({ at, side }: Place): number => {
    const { text: was } = draft.paragraphs[at - 1];
    steps.push(...draft.make({ do: 'add', at, side, was, paragraphs: [BLANK] }));
    return side === 'after' ? at + 1 : at;
  };
  let next = place;
  for (let i = 0; i < groups.length; i++) {
    const group = groups[i];
    const isCell = (at: number) => draft.paragraphs[at - 1]?.cell !== undefined;
    const above = () => (next.side === 'after' ? next.at : next.at - 1);
    if (group.kind === 'table' && isCell(above())) next = { at: blank(next), side: 'after' };
    if (group.kind !== 'table' || !isCell(above() + 1)) {
      next = write(group, next, own[i]);
      continue;
    }
    // Another table follows. What is to be between them has to be there first.
    const follows = groups[i + 1];
    const first = above() + 1;
    if (follows?.kind === 'texts') write(follows, next, own[++i]);
    else blank(next);
    const { at } = write(group, { at: first, side: 'before' }, own[groups.indexOf(group)]);
    next = { at: at + (follows?.kind === 'texts' ? follows.blocks.length : 1), side: 'after' };
  }
  const ids = own.flatMap((one) => one.ids);
  const made = own.flatMap((one) => one.made);
  const numbered = blocks.some((block) => block.kind === 'paragraph' && block.role === 'heading');
  return { added: { kind: 'add', ids, made, steps }, numbered };
}
type Made = Extract<Change, { kind: 'add' }>['made'][number];
type Texts = Extract<Block, { kind: 'paragraph' }>;
type Group = { kind: 'table'; rows: string[][] } | { kind: 'texts'; blocks: Texts[] };
/** Paragraphs that follow each other go in one step, and a table in one of its own. */
function grouped(blocks: Block[]): Group[] {
  const groups: Group[] = [];
  for (const block of blocks) {
    const last = groups[groups.length - 1];
    if (block.kind === 'table') groups.push(block);
    else if (last?.kind === 'texts') last.blocks.push(block);
    else groups.push({ kind: 'texts', blocks: [block] });
  }
  return groups;
}
/** Typed numbers of headings that were in order, and aren't any more. */
function inOrder(desk: Desk): Change[] {
  const { draft } = desk;
  const before = asHeadings(draft.read.info.paragraphs);
  if (headingNumbers(before).size) return [];
  const { texts, steps } = wordsOf(
    desk,
    [...headingNumbers(asHeadings(draft.paragraphs), before)].map(([at, one]) => ({
      ...{ at, edits: [one] },
      now: applyEdits(draft.paragraphs[at - 1].text, [one]),
    })),
  );
  return steps.length
    ? [{ kind: 'words', what: 'renumber', ids: texts.map(({ id }) => id), texts, steps }]
    : [];
}

/** Paragraphs, a section with its heading, or a table. */
export function remove(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const { paragraphs } = draft;
  const section = one.section === undefined ? undefined : sectionIn(one.section, desk);
  const table = one.table === undefined ? undefined : tableIn(one.table, desk).now;
  const places = section
    ? stretchTo(section.from, section.to)
    : table
      ? paragraphs.flatMap(({ cell }, i) => (cell?.table === table ? [i + 1] : []))
      : (paragraphsIn(one.p, desk) ?? refuse('say what goes: "p":12, "section":6 or "table":1'));
  const [first] = places;
  const part = !section && !table && places.length === 1 && draft.partOf(first);
  if (part) {
    // Only some of its words are selected: those go.
    const { text } = paragraphs[first - 1];
    const now = applyEdits(text, [{ ...part, text: '' }])
      .replace(/ {2,}/g, ' ')
      .trim();
    const { texts, steps } = wordsOf(desk, [{ at: first, now }]);
    return [{ kind: 'words', what: 'edit', ids: texts.map(({ id }) => id), texts, steps }];
  }
  if (!places.every((at) => draft.touches(at))) outside();
  const tables = [...new Set(places.flatMap((at) => paragraphs[at - 1].cell?.table ?? []))];
  for (const own of tables) {
    const cells = paragraphs.filter(({ cell }) => cell?.table === own).length;
    const named = places.filter((at) => paragraphs[at - 1].cell?.table === own);
    if (named.length < cells)
      refuse(
        `${draft.shown(named[0])} is a cell of table ${own}. Empty it with cells, or take its row out with rows`,
      );
  }
  const [ids, texts] = [draft.ids, paragraphs.map(({ text }) => text)];
  const change: Change = {
    ...{ kind: 'remove', ids: places.map((at) => ids[at - 1]) },
    texts: places.filter((at) => !paragraphs[at - 1].cell).map((at) => texts[at - 1]),
    ...(section && { section: section.title }),
    ...(tables.length > 0 && { table: true }),
    steps: [],
  };
  // Tables first: a document can't end with one, and those after them stay for that.
  for (const own of [...tables].sort((a, b) => b - a))
    change.steps.push(...draft.make({ do: 'removeTable', table: own }));
  const others = places
    .filter((at) => !paragraphs[at - 1].cell)
    .map((at) => draft.numberOf(ids[at - 1]));
  change.steps.push(...takeOut(draft, others));
  const isHeading = places.some((at) => levelsOf(paragraphs)[at - 1]);
  return isHeading ? [change, ...inOrder(desk)] : [change];
}
/** Takes paragraphs out that are in no table, from the last one on. */
export function takeOut(draft: Draft, places: number[]): Step[] {
  return stretchesOf(places).flatMap(({ from, to }) => {
    const blank = keepApart(draft, from, to);
    const start = from + blank.length;
    const was = draft.paragraphs.slice(start - 1, to + blank.length).map(({ text }) => text);
    return [...blank, ...draft.make({ do: 'remove', at: start, was })];
  });
}
const stretchTo = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => from + i);
/** Paragraphs, or a section, to another place. */
export function move(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const section = one.section === undefined ? undefined : sectionIn(one.section, desk);
  const places = section
    ? stretchTo(section.from, section.to)
    : (paragraphsIn(one.p, desk) ?? refuse('say what moves: "p":"12-15" or "section":6'));
  const [first, last] = [places[0], places[places.length - 1]];
  if (last - first + 1 !== places.length)
    refuse('what moves has to be together: move one stretch at a time');
  if (!places.every((at) => draft.touches(at))) outside();
  const { at, side } = placeIn({ ...one, ...(one.to !== undefined && { after: one.to }) }, desk);
  if (places.includes(at))
    refuse(`${draft.shown(at)} is one of those that move. Name another place`);
  if (side === 'after' ? at === first - 1 : at === last + 1) same();
  const [ids, texts] = [draft.ids, draft.paragraphs.map(({ text }) => text)];
  const own = places.map((one) => ids[one - 1]);
  const beside = ids[at - 1];
  const now = (id: string) => draft.numberOf(id);
  const steps = keepApart(draft, first, last);
  // At its new place a table may come beside another one as well.
  const isCell = (id?: string) => (id ? draft.paragraphs[now(id) - 1].cell : undefined);
  const next = draft.ids[now(beside) - (side === 'after' ? 0 : 2)];
  const [above, below] = side === 'after' ? [beside, next] : [next, beside];
  const blank = (id: string, on: Side) => {
    const [place, was] = [now(id), draft.paragraphs[now(id) - 1].text];
    steps.push(...draft.make({ do: 'add', at: place, side: on, was, paragraphs: [BLANK] }));
    return draft.ids[on === 'after' ? place : place - 1];
  };
  let target = { id: beside, side };
  if (isCell(own[0]) && isCell(above)) target = { id: blank(above, 'after'), side: 'after' };
  if (isCell(own[own.length - 1]) && isCell(below))
    target = { id: blank(below, 'before'), side: 'before' };
  steps.push(
    ...draft.make({
      ...{ do: 'move', at: now(own[0]), was: texts.slice(first - 1, last) },
      ...{ to: now(target.id), side: target.side },
      beside: draft.paragraphs[now(target.id) - 1].text,
    }),
  );
  const change: Change = {
    ...{ kind: 'move', ids: own, steps, side, beside },
    texts: texts.slice(first - 1, last),
    ...(section && { section: section.title }),
  };
  return section ? [change, ...inOrder(desk)] : [change];
}
