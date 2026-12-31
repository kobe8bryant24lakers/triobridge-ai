// Two tables that touch are one in Word: an empty paragraph keeps them apart.
import type { NewParagraph, Step } from '../../document/types';
import type { Draft } from './desk';

export const BLANK: NewParagraph = { parts: [], style: { key: 'normal' } };

/** Whether nothing but these paragraphs, from one to another, keeps two tables apart. */
export const isBetween = ({ paragraphs }: Draft, from: number, to: number): boolean =>
  Boolean(paragraphs[from - 2]?.cell && paragraphs[to]?.cell);

/** An empty paragraph before some that go, where two tables would touch without them. */
export function keepApart(draft: Draft, from: number, to: number): Step[] {
  if (!isBetween(draft, from, to)) return [];
  const { text: was } = draft.paragraphs[from - 1];
  return draft.make({ do: 'add', at: from, side: 'before', was, paragraphs: [BLANK] });
}
