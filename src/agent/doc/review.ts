// A look at the document after changes: what isn't as it was to be, and what looks wrong now that
// didn't before.
import { flaws } from '../../document/tidy';
import type { Round } from './apply';
import { placesOf } from './map';
import { isWithin, type DocRead, type Stretch } from './read';

export type Issue =
  /** A paragraph reads otherwise than it was to. */
  | { kind: 'differs'; at: number; text: string }
  /** Words that come twice, a bracket that is open and the like, which weren't there before. */
  | { kind: 'flaw'; at: number; words: string }
  /** Numbers of headings, or their levels, are out of order now. */
  | { kind: 'numbers' | 'levels' | 'uneven' | 'headings'; at: number[]; words: string[] }
  | { kind: 'term'; from: string; at: number[] };

/** What was wrong before is of interest as well, where the request is about it. */
export interface Asked {
  /** Mistakes are to be corrected: what is open has to be closed. */
  slips?: boolean;
  /** Headings and their numbers are to be put in order. */
  headings?: boolean;
  /** Only in these paragraphs. */
  within?: Stretch;
}
export function review(
  rounds: Round[],
  first: DocRead,
  now: DocRead,
  termsLeft: { from: string; at: number[] }[],
  { slips, headings, within }: Asked = {},
): Issue[] {
  const issues: Issue[] = [];
  const last = rounds[rounds.length - 1];
  const { paragraphs } = now.info;
  for (const { id, text } of last?.differs ?? []) {
    const at = last.after.ids.indexOf(id) + 1;
    if (at) issues.push({ kind: 'differs', at, text });
  }
  const before = new Set(
    first.info.paragraphs.flatMap(({ text }) => flaws(text).map(({ words }) => words)),
  );
  const isMeant = (at: number) => !within || isWithin(at, within);
  paragraphs.forEach(({ text, key }, i) => {
    const isAsked = slips && key !== 'contents' && isMeant(i + 1);
    for (const { kind, words } of flaws(text))
      if (kind !== 'blank' && ((isAsked && kind === 'open') || !before.has(words)))
        issues.push({ kind: 'flaw', at: i + 1, words });
  });
  for (const kind of ['numbers', 'levels', 'uneven', 'headings'] as const) {
    if (!headings && (kind === 'headings' || first.noticed.some((one) => one.kind === kind)))
      continue;
    for (const { at, words } of now.noticed.filter((one) => one.kind === kind))
      issues.push({ kind, at, words });
  }
  return [...issues, ...termsLeft.map(({ from, at }): Issue => ({ kind: 'term', from, at }))];
}
/** An issue for the model. */
export function tellIssue(issue: Issue): string {
  switch (issue.kind) {
    case 'differs':
      return `¶${issue.at} was to read “${issue.text.slice(0, 200)}”, and doesn’t.`;
    case 'flaw':
      return `¶${issue.at} has “${issue.words}”.`;
    case 'numbers':
      return `Numbers are out of order: ${placesOf(issue.at)} (${issue.words.join(', ')}). renumber puts them right.`;
    case 'headings':
      return `Meant as headings, but plain text: ${placesOf(issue.at)} (${issue.words.join(', ')}). style makes them headings.`;
    case 'levels':
      return `A heading level is left out at ${placesOf(issue.at)} (${issue.words.join(', ')}).`;
    case 'uneven':
      return `Headings that are counted together have different levels: ${placesOf(issue.at)} (${issue.words.join(', ')}). style puts them right.`;
    case 'term':
      return `“${issue.from}” is still in ${placesOf(issue.at)}.`;
  }
}
