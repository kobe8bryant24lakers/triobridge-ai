// Carries changes out in the document and takes them back. What to do is worked out here, in one
// place for every connection to Word; they only carry out one small step after the other.
import { aligned } from '../../document/align';
import { editsBetween } from '../../document/edits';
import { HAS_OBJECTS } from '../../document/messages';
import type {
  CommentInfo,
  DocumentAccess,
  DocumentInfo,
  Look,
  NewParagraph,
  Paragraph,
  Reply,
  Step,
  StyleName,
  TrackedChange,
} from '../../document/types';
import { keepApart } from './apart';
import { Draft, type DocChange } from './desk';
import { readDocument, type DocRead } from './read';

/** As many steps go at once: it can be stopped in between, and says how far it is. */
const AT_ONCE = 40;

/** A document as it was read, and what its paragraphs are called. */
export interface Snapshot {
  info: DocumentInfo;
  ids: string[];
}
/** Changes that were made in one go, with all that is needed to take them back. */
export interface Round {
  changes: DocChange[];
  before: Snapshot;
  after: Snapshot;
  /** As tracked changes. */
  track: boolean;
  /**
   * Tracked changes that were there before, by the paragraph they are in, or, for one that was
   * taken out, by its id after a “-”.
   */
  kept: Map<string, TrackedChange[]>;
  comments: string[];
  resolved: string[];
  /** Comments that were taken out, each with the paragraph it was in. */
  uncommented: { id: string; comment: CommentInfo }[];
  /** Paragraphs that Word made something else of, and how they were to read. */
  differs: { id: string; text: string }[];
}
export interface Refused {
  change: DocChange;
  why: string;
  /** Some of it is done. */
  halfway: boolean;
}
export interface Applied {
  rounds: Round[];
  done: DocChange[];
  refused: Refused[];
  /** The document as it is now. */
  read: DocRead;
  stopped?: boolean;
}
export interface ApplyOptions {
  track: boolean;
  signal?: AbortSignal;
  progress?: (done: number) => void;
  /** Works operations out once more, where the paragraphs are after one that couldn't be done. */
  again?: (ops: Set<number>, now: DocRead, numbers: Map<number, number>) => DocChange[];
}

const namesOf = ({ paragraphs }: DocumentInfo) => paragraphs.map((_, i) => `p${i + 1}`);
/**
 * What paragraphs are called in a later read. Those that nobody knows get names of their own. While
 * something is taken back, others may turn up in the place of those that are missing.
 */
function named(
  { info, ids }: Snapshot,
  now: DocumentInfo,
  others: 'x' | 'back' = 'x',
): { ids: string[]; edited: Set<string>; same: boolean } {
  const { numbers, edited } = aligned(info.paragraphs, now.paragraphs, others === 'back');
  const own: string[] = [];
  for (const [before, at] of numbers) own[at - 1] = ids[before - 1];
  return {
    ids: now.paragraphs.map((_, i) => own[i] ?? `${others}${i + 1}`),
    edited: new Set([...edited].map((at) => ids[at - 1])),
    same: !edited.size && numbers.size === ids.length && ids.length === now.paragraphs.length,
  };
}

/** Where the paragraphs of one read are in a later one, but for those that were changed since. */
export function numbersSince(
  before: DocRead,
  now: DocRead,
): { numbers: Map<number, number>; same: boolean } {
  const { numbers, edited } = aligned(before.info.paragraphs, now.info.paragraphs);
  const { length } = before.info.paragraphs;
  const same = !edited.size && numbers.size === length && length === now.info.paragraphs.length;
  edited.forEach((at) => numbers.delete(at));
  return { numbers, same };
}

/** Asks which tracked changes there are already where something is going to change. */
async function trackedBefore(access: DocumentAccess, read: DocRead, changes: DocChange[]) {
  const kept = new Map<string, TrackedChange[]>();
  if (!read.info.tracked) return kept;
  const own = [
    ...new Set(changes.flatMap(({ ids }) => ids.filter((id) => id.startsWith('p')))),
  ].map((id) => Number(id.slice(1)));
  const steps: Step[] = own.flatMap((at) => [
    { do: 'tracked', at, count: 1 },
    { do: 'tracked', at, count: 0 },
    { do: 'tracked', at: at + 1, count: 0 },
  ]);
  const { replies } = await access.run(steps, read.info.id, false);
  own.forEach((at, i) => {
    const [within, above, below] = replies
      .slice(i * 3, i * 3 + 3)
      .map(({ tracked = [] }) => tracked);
    kept.set(`p${at}`, within ?? []);
    kept.set(`-p${at}`, [...(above ?? []), ...(within ?? []), ...(below ?? [])]);
  });
  return kept;
}

/** Makes changes, from the first to the last or until one is refused. */
async function applySome(
  access: DocumentAccess,
  changes: DocChange[],
  read: DocRead,
  { track, signal, progress }: ApplyOptions,
): Promise<{
  round?: Round;
  refused?: Refused;
  left: DocChange[];
  now: DocRead;
  stopped?: boolean;
}> {
  const { id } = read.info;
  const kept = track
    ? await trackedBefore(access, read, changes)
    : new Map<string, TrackedChange[]>();
  // What is really done, to know what the paragraphs are called afterwards.
  const draft = new Draft(read, { track });
  const done: DocChange[] = [];
  const replies: Reply[] = [];
  let refused: Refused | undefined;
  let stopped = false;
  let next = 0;
  const run = async (steps: Step[]) => {
    const result = await access.run(steps, id, track);
    draft.make(...steps.slice(0, result.replies.length).filter((step) => step.do !== 'settle'));
    replies.push(...result.replies);
    return result;
  };
  while (next < changes.length && !refused) {
    if (signal?.aborted) {
      stopped = true;
      break;
    }
    const batch = [changes[next]];
    let count = changes[next].steps.length;
    while (next + batch.length < changes.length) {
      const { steps } = changes[next + batch.length];
      if (count + steps.length > AT_ONCE) break;
      count += steps.length;
      batch.push(changes[next + batch.length]);
    }
    let steps = batch.flatMap((change) => change.steps.map((step) => ({ step, change })));
    while (steps.length) {
      const { replies: own, failed } = await run(steps.map(({ step }) => step));
      if (!failed) break;
      const { step, change } = steps[own.length];
      const rest = steps.slice(own.length + 1);
      const isFirst = change.steps[0] === step;
      // Between two words there is a footnote: only what differs word by word can be changed.
      if (failed === HAS_OBJECTS && step.do === 'words') {
        const now =
          change.kind === 'words'
            ? change.texts.find(({ was }) => was === step.was)?.now
            : undefined;
        const edits = now === undefined ? [] : editsBetween(step.was, now, { fine: true });
        const { failed: again } = edits.length ? await run([{ ...step, edits }]) : { failed };
        if (!again) {
          steps = rest;
          continue;
        }
      }
      refused = { change, why: failed, halfway: !isFirst };
      done.push(...batch.slice(0, batch.indexOf(change)));
      next += batch.indexOf(change) + 1;
      break;
    }
    if (refused) break;
    done.push(...batch);
    next += batch.length;
    progress?.(done.length);
  }
  const now = await readDocument(access);
  const ids = named({ info: draft.after, ids: draft.ids }, now.info).ids;
  const made = [...done, ...(refused?.halfway ? [refused.change] : [])];
  const round: Round | undefined = made.length
    ? {
        ...{ changes: made, track, kept },
        before: { info: read.info, ids: namesOf(read.info) },
        after: { info: now.info, ids },
        comments: replies.flatMap((reply) => reply.id ?? []),
        resolved: made.flatMap((one) => (one.kind === 'resolve' ? one.comments : [])),
        uncommented: made.flatMap((one) =>
          one.kind === 'uncomment'
            ? one.comments.map((comment, i) => ({ id: one.ids[i], comment }))
            : [],
        ),
        differs: differsFrom(draft, now.info, ids, made),
      }
    : undefined;
  return { round, refused, left: refused ? changes.slice(next) : [], now, stopped };
}

/** The paragraphs of some changes that don't read as they were to. */
function differsFrom(draft: Draft, now: DocumentInfo, ids: string[], changes: DocChange[]) {
  const touched = new Set(
    changes.flatMap((one) => (one.kind === 'words' || one.kind === 'add' ? one.ids : [])),
  );
  return draft.ids.flatMap((id, i) => {
    const { text } = draft.paragraphs[i];
    const own = now.paragraphs[ids.indexOf(id)];
    return touched.has(id) && own?.text !== text ? [{ id, text }] : [];
  });
}

/** Makes changes, and goes on after one that Word refuses. */
export async function applyChanges(
  access: DocumentAccess,
  changes: DocChange[],
  read: DocRead,
  options: ApplyOptions,
): Promise<Applied> {
  const applied: Applied = { rounds: [], done: [], refused: [], read };
  const { again, progress } = options;
  let pending = changes;
  let numbers = new Map(read.info.paragraphs.map((_, i) => [i + 1, i + 1]));
  while (pending.length) {
    const { length } = applied.done;
    const own = { ...options, progress: (count: number) => progress?.(length + count) };
    const { round, refused, left, now, stopped } = await applySome(
      access,
      pending,
      applied.read,
      own,
    );
    applied.read = now;
    if (round) {
      applied.rounds.push(round);
      applied.done.push(...round.changes.filter((one) => one !== refused?.change));
      const { ids } = round.after;
      numbers = new Map(
        [...numbers].flatMap(([first, last]) => {
          const at = ids.indexOf(`p${last}`) + 1;
          return at ? [[first, at] as [number, number]] : [];
        }),
      );
    }
    if (refused) applied.refused.push(refused);
    if (stopped) applied.stopped = true;
    if (!refused || !left.length || !again || stopped) break;
    pending = again(new Set(left.map(({ op }) => op)), now, numbers);
  }
  return applied;
}

const isNew = (id: string) => id.startsWith('n');

/**
 * How the document is without the changes of a round, as far as the person left them alone. First
 * the tracked changes are rejected, then what is still different is put right by hand.
 */
interface Wanted extends Snapshot {
  /** Changes that stay, since the person went on with them. */
  left: number;
  /** The paragraphs that have to look as they are here, too. */
  looks: Set<string>;
}
/** Paragraphs and whole tables, as they come one after the other. */
type Node = { id: string } | { rows: string[][][] };
function nodesOf({ ids, info }: Snapshot): Node[] {
  const nodes: Node[] = [];
  let table = 0;
  info.paragraphs.forEach(({ cell }, i) => {
    if (!cell) return void nodes.push({ id: ids[i] });
    const last = nodes[nodes.length - 1];
    if (cell.table !== table || !last || 'id' in last) nodes.push({ rows: [] });
    table = cell.table;
    const { rows } = nodes[nodes.length - 1] as { rows: string[][][] };
    ((rows[cell.row - 1] ??= [])[cell.column - 1] ??= []).push(ids[i]);
  });
  return nodes;
}
const idsOf = (node: Node): string[] => ('id' in node ? [node.id] : node.rows.flat(2));
const share = (one: string[], other: string[]) => one.some((id) => other.includes(id));
/** Puts something back between others: after what was before it, or before what followed. */
function putBack<T>(all: T[], one: T, first: T[], isSame: (a: T, b: T) => boolean): T[] {
  const place = first.indexOf(one);
  const at = (other: T) => all.findIndex((own) => isSame(own, other));
  const isThere = (own: number) => own >= 0;
  const above = first.slice(0, place).reverse().map(at).find(isThere);
  const below = first
    .slice(place + 1)
    .map(at)
    .find(isThere);
  const to = above === undefined ? (below ?? 0) : above + 1;
  return [...all.slice(0, to), one, ...all.slice(to)];
}

function wantedOf(round: Round, now: Snapshot, edited: Set<string>): Wanted {
  const { changes, before, after, track } = round;
  const [first, last, there] = [before, after, now].map(({ ids }) => new Set(ids));
  let left = 0;
  /** It came with this round, as a whole. If the person has changed it since, it stays. */
  const isOurs = (ids: string[]) => {
    const own = ids.some((id) => isNew(id) && last.has(id)) && !ids.some((id) => first.has(id));
    const isTouched = own && ids.some((id) => edited.has(id));
    if (isTouched) left++;
    return own && !isTouched;
  };
  const isGone = (ids: string[]) => !ids.some((id) => last.has(id) || there.has(id));

  const nodes = nodesOf(before);
  /** A table without the rows and columns that are new, and with those that went. */
  const table = ({ rows }: { rows: string[][][] }): Node => {
    const was = nodes.find((one) => 'rows' in one && share(idsOf(one), rows.flat(2)));
    if (!was || 'id' in was) return { rows };
    let own = rows.filter((row) => !isOurs(row.flat()));
    const kept = (own[0] ?? []).map((_, c) => !isOurs(own.flatMap((row) => row[c] ?? [])));
    own = own.map((row) => row.filter((_, c) => kept[c] ?? true));
    was.rows[0].forEach((_, c) => {
      if (!isGone(was.rows.flatMap((row) => row[c] ?? []))) return;
      own = own.map((row) => {
        const cell = was.rows.find((one) => share(one.flat(), row.flat()))?.[c] ?? [];
        return [...row.slice(0, c), cell, ...row.slice(c)];
      });
    });
    for (const row of was.rows)
      if (isGone(row.flat()))
        own = putBack(own, row, was.rows, (a, b) => a === b || share(a.flat(), b.flat()));
    return { rows: own };
  };
  let order = nodesOf(now)
    .filter((node) => !isOurs(idsOf(node)))
    .map((node) => ('id' in node ? node : table(node)));
  const same = (one: Node, other: Node) => share(idsOf(one), idsOf(other));
  // With Track Changes a stretch that the person has written into since can't go back: it was
  // deleted where it was in one go, and would be there twice.
  const moved = changes.flatMap((one) =>
    one.kind === 'move' && !(track && one.ids.some((id) => edited.has(id))) ? one.ids : [],
  );
  // What is to come back, as it is now where it is still there.
  const places = nodes.map((node) => {
    if (isGone(idsOf(node))) return { node, isBack: true };
    const own = share(idsOf(node), moved) ? order.find((one) => same(one, node)) : undefined;
    return { node: own ?? node, isBack: own !== undefined };
  });
  const back = places.filter(({ isBack }) => isBack).map(({ node }) => node);
  // All that moved is taken away first: it is no place for the others to go beside.
  order = order.filter((node) => !back.includes(node));
  const all = places.map(({ node }) => node);
  for (const node of back) order = putBack(order, node, all, same);

  const looks = new Set<string>();
  const [befores, afters, nows] = [before, after, now].map(
    ({ ids, info }) => new Map(ids.map((id, i) => [id, info.paragraphs[i]])),
  );
  const lookOf = ({ style, look, item }: Paragraph) =>
    JSON.stringify([style, look, item?.depth, item?.ordered]);
  const wanted = (id: string): Paragraph => {
    const [was, made, own] = [befores.get(id), afters.get(id), nows.get(id)];
    if (!own || !was) return own ?? was!;
    if (!made) return own;
    if (edited.has(id)) {
      if (was.text !== made.text) left++;
      return own;
    }
    const isOther = lookOf(was) !== lookOf(made);
    if (isOther) looks.add(id);
    return was.text !== made.text || isOther ? was : own;
  };
  const ids: string[] = [];
  const paragraphs: Paragraph[] = [];
  let tables = 0;
  for (const node of order) {
    if ('id' in node) {
      ids.push(node.id);
      paragraphs.push({ ...wanted(node.id), cell: undefined });
      continue;
    }
    tables++;
    node.rows.forEach((row, r) =>
      row.forEach((cells, c) => {
        for (const id of cells) {
          ids.push(id);
          paragraphs.push({ ...wanted(id), cell: { table: tables, row: r + 1, column: c + 1 } });
        }
      }),
    );
  }
  return { ids, info: { ...now.info, paragraphs }, left, looks };
}

const styleOf = ({ key, style }: Paragraph): StyleName =>
  key && key !== 'contents' ? { key } : { name: style };
/** A paragraph that was there, as a new one. */
const again = (one: Paragraph): NewParagraph => ({
  ...{ parts: one.text ? [{ text: one.text }] : [], style: styleOf(one), look: one.look },
  ...(one.item && { item: { depth: one.item.depth, ordered: one.item.ordered } }),
});
/** What of a look differs from another one, where both are known. */
function lookBack(was: Look, now: Look): Look {
  return Object.fromEntries(
    Object.entries(was).filter(([key, value]) => now[key as keyof Look] !== value),
  );
}
/** The places of the longest run of numbers that rise: what is in order already. */
function inOrder(numbers: number[]): Set<number> {
  /** The last place of the best run of each length, and what comes before a place in its run. */
  const ends: number[] = [];
  const before: number[] = [];
  numbers.forEach((own, i) => {
    let [from, to] = [0, ends.length];
    while (from < to) {
      const middle = (from + to) >> 1;
      if (numbers[ends[middle]] < own) from = middle + 1;
      else to = middle;
    }
    before[i] = ends[from - 1] ?? -1;
    ends[from] = i;
  });
  const stays = new Set<number>();
  for (let at = ends[ends.length - 1] ?? -1; at >= 0; at = before[at]) stays.add(at);
  return stays;
}

interface ByHand {
  step: Step;
  track: boolean;
}
/**
 * The steps that lead from a document to how it is to be. `first` is how it was before something
 * was rejected: what came back with that is taken out again as the tracked change it was, and what
 * went with it is made again as one.
 */
function towards(now: Snapshot, wanted: Wanted, first?: Snapshot): ByHand[] {
  const draft = new Draft({ info: now.info, noticed: [] }, { ids: now.ids });
  const steps: ByHand[] = [];
  const make = (step: Step, track = false) =>
    draft.make(step).forEach((one) => steps.push({ step: one, track }));
  const at = (id: string) => draft.numberOf(id);
  const textAt = (number: number) => draft.paragraphs[number - 1].text;
  const goals = new Map(wanted.ids.map((id, i) => [id, wanted.info.paragraphs[i]]));
  const seen = new Map(first?.ids.map((id, i) => [id, first.info.paragraphs[i]]));
  const seenTexts = new Set([...seen.values()].map(({ text }) => text));
  /** Nobody could see it before the rejection. */
  const cameBack = (ids: string[]) =>
    first !== undefined && !ids.some((id) => seenTexts.has(textAt(at(id))));
  /** It was only there as a tracked change. */
  const wasTracked = (ids: string[]) =>
    first !== undefined && ids.some((id) => goals.get(id)?.tracked);
  const goal = nodesOf(wanted);
  const isThere = (ids: string[]) => ids.some((id) => at(id) > 0);

  // Tables: what isn't wanted goes, row by row and column by column, and what is missing comes.
  for (const node of nodesOf(now).reverse()) {
    if ('id' in node) continue;
    const ids = idsOf(node);
    const cellOf = (some: string[]) => {
      const id = some.find((one) => at(one) > 0);
      return id ? draft.paragraphs[at(id) - 1].cell : undefined;
    };
    const number = () => cellOf(ids)!.table;
    const own = goal.find((one) => 'rows' in one && share(idsOf(one), ids));
    if (!own || 'id' in own) {
      make({ do: 'removeTable', table: number() }, cameBack(ids));
      continue;
    }
    const isStrange = (some: string[]) => !some.some((id) => goals.has(id));
    for (let row = node.rows.length; row > 0; row--) {
      const cells = node.rows[row - 1].flat();
      if (isStrange(cells))
        make({ do: 'removeRows', table: number(), at: row, count: 1 }, cameBack(cells));
    }
    const kept = node.rows.filter((row) => !isStrange(row.flat()));
    for (let column = Math.max(...kept.map(({ length }) => length)); column > 0; column--)
      if (isStrange(kept.flatMap((row) => row[column - 1] ?? [])))
        make({ do: 'removeColumn', table: number(), at: column });
    const { rows: grid } = own;
    const cellText = (cell: string[]) => cell.map((id) => goals.get(id)!.text).join('\n');
    /** What is new in a table is called as it was, for the next one to find its place. */
    const rename = (row: number, column: number, [id]: string[]) => {
      const table = number();
      const place = draft.paragraphs.findIndex(
        ({ cell }) => cell?.table === table && cell.row === row && cell.column === column,
      );
      if (id && place >= 0) draft.rename(place + 1, id);
    };
    grid[0].forEach((_, c) => {
      if (isThere(grid.flatMap((row) => row[c] ?? []))) return;
      const there = grid.filter((row) => isThere(row.flat()));
      const cells = there.map((row) => cellText(row[c] ?? []));
      const table = number();
      make(
        c
          ? { do: 'addColumn', table, at: c, side: 'after', cells }
          : { do: 'addColumn', table, at: 1, side: 'before', cells },
      );
      there.forEach((row, r) => rename(r + 1, c + 1, row[c] ?? []));
    });
    grid.forEach((row, r) => {
      if (isThere(row.flat())) return;
      const above = cellOf(grid.slice(0, r).reverse().flat(2));
      const beside = above ?? cellOf(grid.slice(r + 1).flat(2));
      if (!beside) return;
      const side = above ? 'after' : 'before';
      const { table, row: place } = beside;
      const rows = [row.map(cellText)];
      make({ do: 'addRows', table, at: place, side, rows }, wasTracked(row.flat()));
      row.forEach((cell, c) => rename(above ? place + 1 : place, c + 1, cell));
    });
  }

  // Paragraphs and tables in their order: those that are missing come, others move.
  const numbersOf = (node: Node): number[] =>
    idsOf(node)
      .map(at)
      .filter((one) => one > 0);
  const there = goal.filter((node) => numbersOf(node).length > 0);
  const stay = inOrder(there.map((node) => numbersOf(node)[0]));
  const placed = new Set(there.filter((_, i) => stay.has(i)));
  const others = goal.filter((node) => !placed.has(node));
  // The tables come last: without the paragraphs between them two of them would become one.
  const inTurn = [...others.filter((one) => 'id' in one), ...others.filter((one) => 'rows' in one)];
  inTurn.forEach((node) => {
    const i = goal.indexOf(node);
    const isPlaced = (one: Node) => placed.has(one);
    const above = goal.slice(0, i).reverse().find(isPlaced);
    const next = goal.slice(i + 1).find(isPlaced);
    const before = above && numbersOf(above);
    // In a document that is empty now there is one paragraph all the same.
    let beside = before?.length ? before[before.length - 1] : next ? numbersOf(next)[0] : 1;
    const side = before?.length ? 'after' : 'before';
    placed.add(node);
    const own = numbersOf(node);
    const place = side === 'after' ? beside + 1 : beside;
    if (own.length) {
      if (own.includes(beside)) return;
      const blank = keepApart(draft, own[0], own[own.length - 1]);
      steps.push(...blank.map((step) => ({ step, track: false })));
      if (beside > own[0]) beside += blank.length;
      const now = own.map((one) => one + blank.length);
      make({
        ...{ do: 'move', at: now[0], was: now.map(textAt) },
        ...{ to: beside, side, beside: textAt(beside) },
      });
    } else if ('id' in node) {
      const paragraphs = [again(goals.get(node.id)!)];
      make({ do: 'add', at: beside, side, was: textAt(beside), paragraphs }, wasTracked([node.id]));
      draft.rename(place, node.id);
    } else {
      const text = (cell: string[]) => cell.map((id) => goals.get(id)!.text).join(' ');
      const rows = node.rows.map((row) => row.map(text));
      const track = wasTracked(idsOf(node));
      make({ do: 'addTable', at: beside, side, was: textAt(beside), rows }, track);
      node.rows.flat().forEach(([id], n) => id && draft.rename(place + n, id));
    }
  });
  // What isn't wanted goes last: one of them may be what a document has to end with.
  const strange = draft.ids.filter((id, i) => !goals.has(id) && !draft.paragraphs[i].cell);
  for (const id of strange.reverse()) {
    const was = textAt(at(id));
    make({ do: 'remove', at: at(id), was: [was] }, Boolean(was) && cameBack([id]));
  }

  // At last the words and the looks.
  for (const [id, was] of goals) {
    if (!at(id)) continue;
    const { text } = draft.paragraphs[at(id) - 1];
    const own = seen.get(id);
    // More was rejected than what was ours: that is made again as it was, tracked.
    if (text !== was.text)
      make(
        { do: 'words', at: at(id), was: text, edits: editsBetween(text, was.text) },
        first !== undefined && (own?.text !== text || was.tracked === true),
      );
    if (!wanted.looks.has(id)) continue;
    const { style, item, look } = draft.paragraphs[at(id) - 1];
    const track =
      first !== undefined &&
      JSON.stringify([own?.style, own?.look]) !== JSON.stringify([style, look]);
    const dress = { do: 'dress' as const, at: at(id), was: was.text };
    if (style !== was.style) make({ ...dress, style: styleOf(was) }, track);
    if (item?.depth !== was.item?.depth || item?.ordered !== was.item?.ordered) {
      const { depth, ordered } = was.item ?? {};
      make(
        { ...dress, item: depth === undefined ? null : { depth, ordered: Boolean(ordered) } },
        track,
      );
    }
    const other = lookBack(was.look, draft.paragraphs[at(id) - 1].look);
    if (Object.keys(other).length) make({ ...dress, look: other }, track);
  }
  return steps;
}

/** All tracked changes, what is deleted at both ends included. */
const settleAll = (how: 'accept' | 'reject', length: number): Step[] => [
  { do: 'settle', at: length + 1, count: 0, how },
  { do: 'settle', at: 1, count: length, how },
  { do: 'settle', at: 1, count: 0, how },
];
/** Where the tracked changes of a round are now, the last one first. */
function trackedNow(round: Round, now: Snapshot, edited: Set<string>): Step[] {
  const { changes, before, after, kept } = round;
  const how = 'reject' as const;
  const { paragraphs } = now.info;
  const { length } = now.ids;
  /** Nothing was tracked before, and nobody has changed anything since: all there is, is ours. */
  const isAll =
    !before.info.tracked &&
    !edited.size &&
    now.info.tracked === after.info.tracked &&
    now.ids.length === after.ids.length;
  if (isAll) return settleAll(how, length);
  const steps: Extract<Step, { do: 'settle' }>[] = [];
  const add = (at: number, count: number, keep: TrackedChange[] = []) => {
    const same = steps.find((one) => one.at === at && one.count === count);
    if (same) same.keep = [...(same.keep ?? []), ...keep];
    else steps.push({ do: 'settle', at, count, how, ...(keep.length > 0 && { keep }) });
  };
  const touched = new Set(changes.flatMap(({ ids }) => ids));
  // New rows and tables go with their whole table. In one that is a tracked change itself nobody
  // can tell what came first: that is taken back by hand.
  const wasTracked = (id: string) =>
    before.info.paragraphs[before.ids.indexOf(id)]?.tracked === true;
  const tables = new Set<number>();
  /** Tables of which something isn't new, or was changed since. */
  const others = new Set<number>();
  for (let i = 0; i < length; i++) {
    const { cell } = paragraphs[i];
    const id = now.ids[i];
    if (cell && touched.has(id)) tables.add(cell.table);
    if (cell && !(isNew(id) && after.ids.includes(id) && !edited.has(id))) others.add(cell.table);
  }
  for (const table of tables) {
    if (!others.has(table)) continue;
    const own = paragraphs.flatMap(({ cell }, i) => (cell?.table === table ? [i + 1] : []));
    if (own.some((at) => wasTracked(now.ids[at - 1]))) continue;
    const isEdited = own.some((at) => edited.has(now.ids[at - 1]));
    const keep = own.flatMap((at) => kept.get(now.ids[at - 1]) ?? []);
    if (!isEdited) add(own[0], own.length, keep);
    else
      for (const at of own)
        if (touched.has(now.ids[at - 1]) && !isNew(now.ids[at - 1]) && !edited.has(now.ids[at - 1]))
          add(at, 1, kept.get(now.ids[at - 1]));
  }
  // New paragraphs that follow each other are one tracked change.
  const stuck = changes.filter(
    (one) => one.kind === 'move' && one.ids.some((id) => edited.has(id)),
  );
  const fixed = new Set(stuck.flatMap(({ ids }) => ids));
  const moved = new Set(
    changes.flatMap((one) => (one.kind === 'move' && !stuck.includes(one) ? one.ids : [])),
  );
  // So are the tables between them: one that goes later could touch another one.
  const isWhole = (at: number) => {
    const { cell } = paragraphs[at] ?? {};
    return cell !== undefined && tables.has(cell.table) && !others.has(cell.table);
  };
  for (let i = 0; i < length; i++) {
    const own = (at: number) =>
      isWhole(at) ||
      (now.ids[at] !== undefined &&
        !paragraphs[at].cell &&
        ((isNew(now.ids[at]) && after.ids.includes(now.ids[at])) || moved.has(now.ids[at])) &&
        !edited.has(now.ids[at]));
    if ((paragraphs[i].cell && !isWhole(i)) || edited.has(now.ids[i])) continue;
    if (own(i)) {
      let last = i;
      while (own(last + 1)) last++;
      add(i + 1, last - i + 1);
      i = last;
    } else if (touched.has(now.ids[i]) && !fixed.has(now.ids[i]))
      add(i + 1, 1, kept.get(now.ids[i]));
  }
  // What was taken out is right before one of the paragraphs that follow.
  const gone = before.ids.filter((id) => moved.has(id) || !after.ids.includes(id));
  const stays = (id: string) => !gone.includes(id) && !fixed.has(id) && now.ids.includes(id);
  for (const id of gone) {
    const place = before.ids.indexOf(id);
    const above = before.ids.slice(0, place).reverse().find(stays);
    const below = before.ids.slice(place + 1).find(stays);
    const from = above ? now.ids.indexOf(above) + 1 : 0;
    const to = below ? now.ids.indexOf(below) + 1 : length + 1;
    for (let at = from + 1; at <= to; at++) add(at, 0, kept.get(`-${id}`));
  }
  // From the end. Of two at one place that with paragraphs comes first.
  return steps.sort((a, b) => b.at - a.at || b.count - a.count);
}

/** How often what is still different is put right. */
const MOST_TRIES = 3;
/** Takes back what one round changed, and says how much of it stays. */
async function takeBackOne(access: DocumentAccess, round: Round): Promise<number> {
  const { info } = await readDocument(access);
  const { id } = info;
  const { ids, edited } = named(round.after, info);
  let now: Snapshot = { info, ids };
  const wanted = wantedOf(round, now, edited);
  const notes = [
    ...round.comments.map((own): Step => ({ do: 'uncomment', id: own })),
    ...round.resolved.map((own): Step => ({ do: 'resolve', id: own, on: false })),
  ].reverse();
  // A comment may be gone by now.
  for (const step of notes) await access.run([step], id, false);
  let first: Snapshot | undefined;
  if (round.track && info.tracked) {
    await access.run(trackedNow(round, now, edited), id, false);
    first = now;
  }
  let { left } = wanted;
  for (let tries = 0; ; tries++) {
    if (first || tries) {
      const { info: own } = await readDocument(access);
      now = { info: own, ids: named(wanted, own, 'back').ids };
    }
    const steps = towards(now, wanted, first);
    if (!steps.length) break;
    if (tries === MOST_TRIES) {
      // Word doesn't do what it is asked to: the person has to know.
      left++;
      break;
    }
    // Those that are tracked and those that aren't go in turns.
    for (let i = 0; i < steps.length;) {
      const { track } = steps[i];
      const end = steps.findIndex((one, n) => n > i && one.track !== track);
      const some = steps.slice(i, end < 0 ? undefined : end);
      const { failed } = await access.run(
        some.map(({ step }) => step),
        id,
        track,
      );
      if (failed) break;
      i += some.length;
    }
  }
  // It reads as it did when nothing was tracked: a mark that is left somewhere is one of ours.
  const isUntouched = !edited.size && !ids.some((own) => own.startsWith('x'));
  if (first && !round.before.info.tracked && !left && isUntouched) {
    // Nothing was done since it was read.
    const own = now.info;
    if (own.tracked) await access.run(settleAll('accept', own.paragraphs.length), id, false);
  }
  await comment(access, round, wanted);
  return left;
}
/** Writes comments anew that were taken out, where their paragraphs still are. */
async function comment(access: DocumentAccess, { uncommented }: Round, wanted: Wanted) {
  if (!uncommented.length) return;
  const { info } = await readDocument(access);
  const { ids } = named(wanted, info, 'back');
  for (const { id, comment } of uncommented) {
    const at = ids.indexOf(id) + 1;
    if (!at) continue;
    const { text: was } = info.paragraphs[at - 1];
    const from = comment.on ? was.indexOf(comment.on) : -1;
    const part = from < 0 ? undefined : { from, to: from + comment.on.length };
    const answers = comment.replies.map(({ author, text }) => `${author}: ${text}`);
    const text = [comment.text, ...answers].join('\n');
    await access.run([{ do: 'comment', at, was, ...(part && { part }), text }], info.id, false);
  }
}
/** What can't be had back as it was: tracked changes that were settled, and who wrote a comment. */
export type Lost = 'settled' | 'comments';
/**
 * Takes back what some rounds changed, the last one first. What the person has changed since stays.
 */
export async function takeBack(
  access: DocumentAccess,
  document: string,
  rounds: Round[],
): Promise<{ left: number; stays: Lost[] }> {
  const { failed } = await access.run([], document, false);
  if (failed) throw new Error(failed);
  let left = 0;
  const stays: Lost[] = [];
  for (const round of [...rounds].reverse()) {
    left += await takeBackOne(access, round);
    // What others had tracked can't be had back once it is accepted or rejected.
    if (round.changes.some(({ kind }) => kind === 'settle')) stays.push('settled');
    if (round.uncommented.length) stays.push('comments');
  }
  return { left, stays };
}

/** Takes over the tracked changes of some rounds, and only those. */
export async function accept(
  access: DocumentAccess,
  document: string,
  rounds: Round[],
): Promise<void> {
  for (const round of [...rounds].reverse()) {
    const { info } = await readDocument(access);
    if (!info.tracked) return;
    const { ids, edited } = named(round.after, info);
    const steps = trackedNow(round, { info, ids }, edited).map((step): Step =>
      step.do === 'settle' ? { ...step, how: 'accept' } : step,
    );
    const { failed } = await access.run(steps, document, false);
    if (failed) throw new Error(failed);
  }
}
