import { markupOf } from '../core/markup';
import type { Edit } from './types';

/** A text of which less than this stays between its first and last change is written anew. */
const STAYS = 0.4;

/**
 * What has to change in a paragraph for it to read `now`, word by word: whole words, and single
 * characters of Chinese and the like. Where hardly anything stays it is one change, which is
 * easier to read than many small ones. With `fine` it never is.
 */
export function editsBetween(was: string, now: string, { fine = false } = {}): Edit[] {
  if (was === now) return [];
  const markup = markupOf(was, now, undefined, fine);
  if (!markup) return [around(was, now)];
  const edits: Edit[] = [];
  let at = 0;
  let stays = 0;
  for (const part of markup.parts) {
    if (part.kind === 'same') {
      at += part.text.length;
      if (edits.length) stays += part.text.length;
      continue;
    }
    const { removed, added } = part.change;
    edits.push({ from: at, to: at + removed.length, text: added });
    at += removed.length;
  }
  const last = markup.parts[markup.parts.length - 1];
  if (last.kind === 'same') stays -= last.text.length;
  const changed = edits.reduce(
    (sum, { from, to, text }) => sum + Math.max(to - from, text.length),
    0,
  );
  if (fine || edits.length < 3 || stays >= STAYS * (stays + changed)) return edits;
  const [first, end] = [edits[0], edits[edits.length - 1]];
  // Its new words are all that isn't the same at both ends.
  return [
    {
      from: first.from,
      to: end.to,
      text: now.slice(first.from, now.length - (was.length - end.to)),
    },
  ];
}
/** One change for all but what is the same at both ends. */
function around(was: string, now: string): Edit {
  let from = 0;
  while (from < was.length && was[from] === now[from]) from++;
  // Half of an emoji is no character.
  if (/[\ud800-\udbff]/.test(was[from - 1] ?? '')) from--;
  let end = 0;
  const most = Math.min(was.length, now.length) - from;
  while (end < most && was[was.length - 1 - end] === now[now.length - 1 - end]) end++;
  if (/[\udc00-\udfff]/.test(was[was.length - end] ?? '')) end--;
  return { from, to: was.length - end, text: now.slice(from, now.length - end) };
}

/** A text with changes that don't overlap, the first one first. */
export const applyEdits = (text: string, edits: Edit[]): string =>
  [...edits]
    .reverse()
    .reduce((all, { from, to, text: words }) => all.slice(0, from) + words + all.slice(to), text);
