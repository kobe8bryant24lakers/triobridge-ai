import { levelsOf, noticed, type Noticed } from '../../document/noticed';
import type { DocumentAccess, DocumentInfo, Paragraph } from '../../document/types';

/** The open document as it was read for a request. */
export interface DocRead {
  info: DocumentInfo;
  /** What looks wrong in it. */
  noticed: Noticed[];
}
export async function readDocument(access: DocumentAccess): Promise<DocRead> {
  const info = await access.overview();
  return { info, noticed: noticed(info.paragraphs) };
}

/** Paragraphs from one number to another. */
export interface Stretch {
  from: number;
  to: number;
}
export const isWithin = (at: number, { from, to }: Stretch) => at >= from && at <= to;

/** A heading with all that is under it. */
export function sectionAt(paragraphs: Paragraph[], at: number): Stretch {
  const levels = levelsOf(paragraphs);
  const level = levels[at - 1] || 9;
  const next = levels.slice(at).findIndex((one) => one > 0 && one <= level);
  return { from: at, to: next < 0 ? paragraphs.length : at + next };
}
/** The heading a paragraph is under, by number. */
export function headingAbove(paragraphs: Paragraph[], at: number): number | undefined {
  const levels = levelsOf(paragraphs);
  for (let i = at - 1; i > 0; i--) if (levels[i - 1]) return i;
  return undefined;
}
/** The level of its main sections: one heading above all others is the title. */
export function topLevel(levels: number[]): number {
  const all = levels.filter(Boolean);
  const common = all.filter((level) => all.indexOf(level) !== all.lastIndexOf(level));
  return all.length ? Math.min(...(common.length ? common : all)) : 1;
}
/** The last paragraph of the title with what is under it, or 0 where there is none. */
export function titleEnd(paragraphs: Paragraph[]): number {
  const levels = levelsOf(paragraphs);
  let at = paragraphs.findIndex(({ text }) => text.trim());
  if (at < 0) return 0;
  const isTitle = paragraphs[at].key === 'title' || (levels[at] && levels[at] < topLevel(levels));
  if (!isTitle) return 0;
  while (paragraphs[at + 1]?.key === 'subtitle') at++;
  return at + 1;
}
/** What is selected, where that is more than a cursor. */
export function selectedIn({ selected }: DocumentInfo): Stretch | undefined {
  if (!selected) return undefined;
  const { from, to } = selected;
  if (from.at === to.at) return from.offset < to.offset ? { from: from.at, to: to.at } : undefined;
  // A selection that ends right before a paragraph has nothing of it.
  return { from: from.at, to: to.offset ? to.at : to.at - 1 };
}
