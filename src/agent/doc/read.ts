import { noticed, type Noticed } from '../../document/noticed';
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
  const { level = 9 } = paragraphs[at - 1] ?? {};
  const next = paragraphs.slice(at).findIndex((one) => one.level && one.level <= level);
  return { from: at, to: next < 0 ? paragraphs.length : at + next };
}
/** The heading a paragraph is under, by number. */
export function headingAbove(paragraphs: Paragraph[], at: number): number | undefined {
  for (let i = at - 1; i > 0; i--) if (paragraphs[i - 1].level) return i;
  return undefined;
}
/** What is selected, where that is more than a cursor. */
export function selectedIn({ selected }: DocumentInfo): Stretch | undefined {
  if (!selected) return undefined;
  const { from, to } = selected;
  if (from.at === to.at) return from.offset < to.offset ? { from: from.at, to: to.at } : undefined;
  // A selection that ends right before a paragraph has nothing of it.
  return { from: from.at, to: to.offset ? to.at : to.at - 1 };
}
