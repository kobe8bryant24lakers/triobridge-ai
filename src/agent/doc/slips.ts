// Slips of form that a model overlooks where a text is to be corrected.
import { flaws, TIDY_KINDS, tidied, type Flaw, type TidyKind } from '../../document/tidy';
import type { Paragraph } from '../../document/types';
import type { Resolved } from './changes';

/** Whether a document writes signs in this way all over: then that is how it is meant. */
export function isUsual(paragraphs: Paragraph[], kind: TidyKind): boolean {
  // A blank at the end says nothing of that.
  const texts = paragraphs.map(({ text }) => text.trimEnd()).filter(({ length }) => length >= 8);
  const own = texts.filter((text) => tidied(text, [kind]) !== text);
  return own.length > 1 && own.length * 3 > texts.length;
}

/** The kind of a slip that needs no thought to be put right. A blank at the end is seen by nobody. */
const kindOf = ({ kind, words }: Flaw): TidyKind | undefined => {
  if (kind === 'slip') return 'slips';
  return kind === 'open' || kind === 'blank' || /\s$/.test(words) ? undefined : kind;
};
/** What is left of them after the changes of an answer, as one more operation. */
export function overlooked(
  { before, after, ids }: Resolved,
  isMeant: (at: number) => boolean,
): { op: 'tidy'; p: number[]; do: TidyKind[] } | undefined {
  const { paragraphs } = before.info;
  const kinds = TIDY_KINDS.filter((kind) => !isUsual(paragraphs, kind));
  const p = after.paragraphs.flatMap(({ text, key }, i) => {
    const at = Number(/^p(\d+)$/.exec(ids[i])?.[1] ?? 0);
    if (!at || key === 'contents' || !isMeant(at)) return [];
    const isLeft = flaws(text).some((one) => kinds.includes(kindOf(one)!));
    return isLeft ? [at] : [];
  });
  return p.length ? { op: 'tidy', p, do: kinds } : undefined;
}
