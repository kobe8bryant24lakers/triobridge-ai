import { memoryDocument, type Given, type MemoryDocument } from '../../src/document/memory';
import type { Step } from '../../src/document/types';

/** A document in memory. A text stands for a paragraph, with # for headings and - for lists. */
export const documentWith = (
  paragraphs: Given[],
  options?: Parameters<typeof memoryDocument>[1],
): MemoryDocument => memoryDocument(paragraphs, options);
/** Its paragraphs as they read now. */
export const textsOf = (doc: MemoryDocument): string[] =>
  doc.info().paragraphs.map(({ text }) => text);
/** Carries steps out, and fails when one of them can't be. */
export async function carry(doc: MemoryDocument, steps: Step[], track = true) {
  const { replies, failed } = await doc.run(steps, doc.info().id, track);
  if (failed) throw new Error(failed);
  return replies;
}
