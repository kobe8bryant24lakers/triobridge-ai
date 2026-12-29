import type { Cell } from './types';

// Labels of a column, such as regions or states: whether two of them can mean the same.

/** A label without stray spaces, wide letters and capitals. */
export const plainly = (value: Cell): string =>
  String(value ?? '')
    .normalize('NFKC')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
const wordsOf = (text: string) =>
  text.split(/[^\p{L}\p{N}.+]+/u).filter((word) => /[^.]/.test(word));
/** Without what isn't said: signs and spaces. */
const bare = (text: string) => text.replace(/[^\p{L}\p{N}]/gu, '');
/**
 * What makes two labels out of one, however little it is: a number, one letter as in “Team A”, a
 * grade’s + or −, and a “not”.
 */
function marksOf(text: string): string {
  const some = text.match(/\d+|[+-]$|[未不无非没]|\b(?:not|no|non|never|without)\b/g) ?? [];
  const words = wordsOf(text);
  const single = words.length > 1 ? words.filter((word) => /^(?:[a-z]|[ivx]+)$/.test(word)) : [];
  return JSON.stringify([...some, ...single]);
}
/** How many letters are other, missing or too many, two that changed places being one. */
function slips(one: string, other: string): number {
  let [before, last] = [[] as number[], Array.from({ length: other.length + 1 }, (_, i) => i)];
  for (let i = 1; i <= one.length; i++) {
    const row = [i];
    for (let k = 1; k <= other.length; k++) {
      const same = one[i - 1] === other[k - 1];
      const isSwapped =
        i > 1 && k > 1 && one[i - 1] === other[k - 2] && one[i - 2] === other[k - 1];
      row[k] = Math.min(
        ...[last[k] + 1, row[k - 1] + 1, last[k - 1] + (same ? 0 : 1)],
        isSwapped ? before[k - 2] + 1 : Infinity,
      );
    }
    [before, last] = [last, row];
  }
  return last[other.length];
}
/** Whether two words are one: the same, a short form of it, or a slip of the hand. */
function isSameWord(one: string, other: string): boolean {
  const [short, long] = [one, other].sort((a, b) => bare(a).length - bare(b).length);
  const [part, whole] = [bare(short), bare(long)];
  if (part === whole) return true;
  if (whole.startsWith(part) && (part.length > 2 || short.endsWith('.'))) return true;
  // In Chinese another character is another word.
  if (/[^\p{Script=Latin}\p{N}]/u.test(part + whole)) return false;
  return part.length > 2 && slips(part, whole) <= (whole.length > 7 ? 2 : whole.length > 3 ? 1 : 0);
}

/**
 * Whether two labels can be the same one: written otherwise, short for the other, or misspelled.
 * “North” and “South” are two, and so are “Phase 1” and “Phase 2”.
 */
export function isSameLabel(one: string, other: string): boolean {
  const [a, b] = [plainly(one), plainly(other)];
  if (bare(a) === bare(b) && marksOf(a) === marksOf(b)) return true;
  // “-” says that there is none.
  if (!bare(a) || !bare(b)) return true;
  if (marksOf(a) !== marksOf(b)) return false;
  const [short, long] = [a, b].sort((x, y) => bare(x).length - bare(y).length);
  if (bare(long).startsWith(bare(short)) || long.endsWith(` ${short}`)) return true;
  const [some, all] = [wordsOf(short), wordsOf(long)];
  if (all.length > 1 && bare(short) === all.map((word) => word[0]).join('')) return true;
  return some.length === all.length && some.every((word, i) => isSameWord(word, all[i]));
}
