// Which paragraph is which, in two reads of one document.
import { myers, tokenize } from '../core/markup';
import type { Paragraph } from './types';

export interface Alignment {
  /** The number now of each paragraph that was there and still is. */
  numbers: Map<number, number>;
  /** Those whose words have changed, by the number they had. */
  edited: Set<number>;
}
/** Differences after which two documents are told to have nothing in common. */
const MOST_CHANGES = 1500;
const keyOf = ({ text, cell }: Paragraph) => (cell ? `${cell.column}\t${text}` : text);
/** How many of the words of two paragraphs are the same, from 0 to 1. */
function likeness(one: string, other: string): number {
  const [a, b] = [tokenize(one), tokenize(other)].map((all) => all.filter((token) => token.trim()));
  if (!a.length || !b.length) return 0;
  const counts = new Map<string, number>();
  for (const token of a) counts.set(token, (counts.get(token) ?? 0) + 1);
  let same = 0;
  for (const token of b) {
    const left = counts.get(token) ?? 0;
    if (left) same++;
    counts.set(token, left - 1);
  }
  return (2 * same) / (a.length + b.length);
}

/**
 * `isAlike`: another text in the place of one that was there is another paragraph. Otherwise it is
 * taken for the same one, written anew.
 */
export function aligned(before: Paragraph[], now: Paragraph[], isAlike = false): Alignment {
  const [a, b] = [before.map(keyOf), now.map(keyOf)];
  const numbers = new Map<number, number>();
  const edited = new Set<number>();
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let end = 0;
  const most = Math.min(a.length, b.length) - start;
  while (end < most && a[a.length - 1 - end] === b[b.length - 1 - end]) end++;
  for (let i = 0; i < start; i++) numbers.set(i + 1, i + 1);
  for (let i = 0; i < end; i++) numbers.set(a.length - i, b.length - i);

  const ops = myers(a.slice(start, a.length - end), b.slice(start, b.length - end), MOST_CHANGES);
  let [x, y] = [start, start];
  let gone: number[] = [];
  let come: number[] = [];
  /** What is between two paragraphs that stay: those with the words of one that was there. */
  const pair = () => {
    const isCell = (at: number, all: Paragraph[]) => Boolean(all[at - 1].cell);
    if (gone.length === come.length && !isAlike)
      gone.forEach((at, i) => {
        if (isCell(at, before) !== isCell(come[i], now)) return;
        numbers.set(at, come[i]);
        edited.add(at);
      });
    else {
      let from = 0;
      for (const at of gone) {
        const own = come.findIndex(
          (other, i) =>
            i >= from &&
            isCell(at, before) === isCell(other, now) &&
            likeness(before[at - 1].text, now[other - 1].text) >= 0.5,
        );
        if (own < 0) continue;
        numbers.set(at, come[own]);
        edited.add(at);
        from = own + 1;
      }
    }
    [gone, come] = [[], []];
  };
  for (const { type } of ops ?? []) {
    if (type === 'removed') gone.push(++x);
    else if (type === 'added') come.push(++y);
    else {
      pair();
      numbers.set(++x, ++y);
    }
  }
  pair();
  cells(before, now, { numbers, edited });
  return { numbers, edited };
}
/** What comes most often. */
function most(values: number[]): number | undefined {
  const counts = new Map<number, number>();
  for (const value of values) counts.set(value, (counts.get(value) ?? 0) + 1);
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0];
}
/** Cells with other words than before are the same ones by the rest of their row. */
function cells(before: Paragraph[], now: Paragraph[], { numbers, edited }: Alignment) {
  const taken = new Set(numbers.values());
  const there = new Map<string, number>();
  now.forEach(({ cell }, i) => {
    if (cell && !taken.has(i + 1)) there.set([cell.table, cell.row, cell.column].join(), i + 1);
  });
  if (!there.size) return;
  const known = before.flatMap(({ cell }, i) => {
    const own = now[(numbers.get(i + 1) ?? 0) - 1]?.cell;
    return cell && own ? [{ cell, own }] : [];
  });
  before.forEach(({ cell }, i) => {
    if (!cell || numbers.has(i + 1)) return;
    const table = known.filter((one) => one.cell.table === cell.table);
    const row = table.filter((one) => one.cell.row === cell.row).map(({ own }) => own.row);
    const place = [most(table.map(({ own }) => own.table)), most(row), cell.column].join();
    const at = there.get(place);
    if (!at) return;
    there.delete(place);
    numbers.set(i + 1, at);
    edited.add(i + 1);
  });
}
