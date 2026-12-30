// Paragraphs that come, go and move.
import { applyEdits } from '../../document/edits';
import { blocksOf, type Block } from '../../document/blocks';
import { headingNumbers } from '../../document/noticed';
import type { NewParagraph, Side, Step } from '../../document/types';
import {
  outside,
  paragraphIn,
  paragraphsIn,
  refuse,
  same,
  sectionIn,
  stretchesOf,
  tableIn,
  textIn,
  type Change,
  type Desk,
  type Draft,
  type Fields,
} from './desk';
import { wordsOf } from './ops-words';
import { styled } from './styles';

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
  if (one.after !== undefined) {
    const named = typeof one.after === 'string' && !/\d/.test(one.after);
    if (named) return { at: sectionIn(one.after, desk).to, side: 'after' };
    if (Number(one.after) === 0) return { at: 1, side: 'before' };
    return { at: edgeOfTable(draft, paragraphIn(one.after, desk, 'last'), 'after'), side: 'after' };
  }
  if (one.before !== undefined) {
    const named = typeof one.before === 'string' && !/\d/.test(one.before);
    if (named) return { at: sectionIn(one.before, desk).from, side: 'before' };
    return { at: edgeOfTable(draft, paragraphIn(one.before, desk), 'before'), side: 'before' };
  }
  return fallback ?? refuse('say where: "after":12, "before":12 or "at":"end"');
}

/** Where the selection ends by now, and whether it is only a cursor. */
function cursorIn(draft: Draft): { at: number; isEmpty: boolean } | undefined {
  const { selected } = draft.read.info;
  const at = selected && draft.numberOf(`p${selected.to.at}`);
  if (!at) return undefined;
  const { from, to } = selected;
  return { at, isEmpty: from.at === to.at && from.offset === to.offset };
}

/** New paragraphs and tables, from Markdown. */
export function insert(desk: Desk, one: Fields): Change[] {
  const { draft } = desk;
  const text =
    textIn(one.text ?? one.content ?? one.with) ??
    refuse('say in text what is to be new, in Markdown');
  let blocks = blocksOf(text);
  if (!blocks.length) refuse('text is empty');
  const cursor = cursorIn(draft);
  const named = one.section !== undefined && one.after === undefined && one.before === undefined;
  const own = named
    ? { at: sectionIn(one.section, desk).to, side: 'after' as const }
    : placeIn(one, desk, cursor && { at: cursor.at, side: 'after' });
  let { at, side } = own;
  if (!draft.touches(at)) outside();
  const anchor = draft.ids[at - 1];
  const beside = draft.paragraphs[at - 1];
  // A model likes to say the heading once more that its text goes under.
  const [first] = blocks;
  if (side === 'after' && beside.level && first.kind === 'paragraph' && blocks.length > 1)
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

  const steps: Step[] = [];
  const ids: string[] = [];
  const made: Extract<Change, { kind: 'add' }>['made'] = [];
  let numbered = false;
  for (const group of grouped(blocks)) {
    const { text: was } = draft.paragraphs[at - 1];
    const before = side === 'after' ? at : at - 1;
    if (group.kind === 'table') {
      const { rows } = group;
      steps.push(...draft.make({ do: 'addTable', at, side, was, rows }));
      const count = rows.length * rows[0].length;
      ids.push(...draft.ids.slice(before, before + count));
      made.push({ rows });
      at = before + count;
    } else {
      const paragraphs: NewParagraph[] = group.blocks.map((block) => styled(draft, block, before));
      numbered ||= group.blocks.some(({ role }) => role === 'heading');
      steps.push(...draft.make({ do: 'add', at, side, was, paragraphs }));
      ids.push(...draft.ids.slice(before, before + paragraphs.length));
      made.push(...paragraphs);
      at = before + paragraphs.length;
    }
    side = 'after';
  }
  if (own.side === 'after') draft.tails.set(anchor, ids[ids.length - 1]);
  if (goes) {
    const empty = draft.numberOf(anchor);
    steps.push(...draft.make({ do: 'remove', at: empty, was: [draft.paragraphs[empty - 1].text] }));
  }
  const added: Change = { kind: 'add', ids, made, steps };
  return numbered ? [added, ...inOrder(desk)] : [added];
}
/** Paragraphs that follow each other go in one step, and a table in one of its own. */
function grouped(blocks: Block[]) {
  type Texts = Extract<Block, { kind: 'paragraph' }>;
  const groups: ({ kind: 'table'; rows: string[][] } | { kind: 'texts'; blocks: Texts[] })[] = [];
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
  const { paragraphs: before } = draft.read.info;
  if (headingNumbers(before).size) return [];
  const { texts, steps } = wordsOf(
    desk,
    [...headingNumbers(draft.paragraphs, before)].map(([at, one]) => ({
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
  const others = places.filter((at) => !paragraphs[at - 1].cell);
  // From the end, so that what is before keeps its number.
  const parts = [
    ...tables.map((own) => ({
      at: places.find((at) => paragraphs[at - 1].cell?.table === own)!,
      own,
    })),
    ...stretchesOf(others).map(({ from, to }) => ({ at: from, to })),
  ].sort((a, b) => b.at - a.at);
  for (const own of parts)
    change.steps.push(
      ...('own' in own
        ? draft.make({ do: 'removeTable', table: own.own })
        : draft.make({ do: 'remove', at: own.at, was: texts.slice(own.at - 1, own.to) })),
    );
  const isHeading = places.some((at) => paragraphs[at - 1].level);
  return isHeading ? [change, ...inOrder(desk)] : [change];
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
  const steps = draft.make({
    ...{ do: 'move', at: first, was: texts.slice(first - 1, last) },
    ...{ to: at, side, beside: texts[at - 1] },
  });
  const change: Change = {
    ...{ kind: 'move', ids: places.map((own) => ids[own - 1]), steps, side, beside: ids[at - 1] },
    texts: texts.slice(first - 1, last),
    ...(section && { section: section.title }),
  };
  return section ? [change, ...inOrder(desk)] : [change];
}
