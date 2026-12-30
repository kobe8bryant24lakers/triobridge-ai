// The text that may change, when that is only a part of the document, while the document changes.
import type { Paragraph } from '../../document/types';
import type { Round } from './apply';
import type { Only } from './desk';

/** Where it is in a later read, by the numbers that paragraphs have there. */
export function regionIn(
  { from, to }: Only,
  numbers: Map<number, number>,
  paragraphs: Paragraph[],
): Only | undefined {
  const own = [...numbers.keys()]
    .filter((at) => at >= from.at && at <= to.at)
    .sort((a, b) => a - b);
  if (!own.length) return undefined;
  const [first, last] = [own[0], own[own.length - 1]];
  const end = numbers.get(last)!;
  return {
    from: { at: numbers.get(first)!, offset: first === from.at ? from.offset : 0 },
    to: { at: end, offset: last === to.at ? to.offset : paragraphs[end - 1].text.length },
  };
}

/** Where it is after changes, none of which was outside of it. */
export function regionAfter({ from, to }: Only, { before, after }: Round): Only | undefined {
  const inside = new Set(before.ids.slice(from.at - 1, to.at));
  const own = after.ids.flatMap((id, i) => (inside.has(id) || id.startsWith('n') ? [i + 1] : []));
  if (!own.length) return undefined;
  const [first, last] = [own[0], own[own.length - 1]];
  const { length } = after.info.paragraphs[last - 1].text;
  // The words behind it are the same as before.
  const behind = before.info.paragraphs[to.at - 1].text.length - to.offset;
  const isSame = (now: number, was: number) => after.ids[now - 1] === before.ids[was - 1];
  return {
    from: { at: first, offset: isSame(first, from.at) ? from.offset : 0 },
    to: { at: last, offset: isSame(last, to.at) ? Math.max(0, length - behind) : length },
  };
}
