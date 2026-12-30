import { resolveChanges, type Resolved } from '../../src/agent/doc/changes';
import { readDocument } from '../../src/agent/doc/read';
import { memoryDocument, type Given, type MemoryDocument } from '../../src/document/memory';
import type { Step } from '../../src/document/types';

/** A document in memory. A text stands for a paragraph, with # for headings and - for lists. */
export const documentWith = (
  paragraphs: Given[],
  options?: Parameters<typeof memoryDocument>[1],
): MemoryDocument => memoryDocument(paragraphs, options);
/** What makes a paragraph long, 200 characters of it, with nothing wrong in it. */
export const FILLER =
  'It says what everybody has to know about this part of the work: who does it, by when it is done, ' +
  'what it costs and whom to ask when something is unclear, and it is kept short so that nobody skips it. ';
/** Its paragraphs as they read now. */
export const textsOf = (doc: MemoryDocument): string[] =>
  doc.info().paragraphs.map(({ text }) => text);
/** Carries steps out, and fails when one of them can't be. */
export async function carry(doc: MemoryDocument, steps: Step[], track = true) {
  const { replies, failed } = await doc.run(steps, doc.info().id, track);
  if (failed) throw new Error(failed);
  return replies;
}

type Options = Parameters<typeof resolveChanges>[2];
/** What the model asks for, worked out on a document. */
export const asked = async (
  doc: MemoryDocument,
  operations: unknown,
  options?: Options,
): Promise<Resolved> => resolveChanges(operations, await readDocument(doc), options);
/** The same, and done. What can't be made fails the test, unless `refusals` says so. */
export async function change(
  doc: MemoryDocument,
  operations: unknown,
  { refusals, track = false, ...options }: Options & { refusals?: boolean; track?: boolean } = {},
): Promise<Resolved> {
  const resolved = await asked(doc, operations, options);
  if (resolved.refused.length && !refusals) throw new Error(resolved.refused.join('\n'));
  await carry(
    doc,
    resolved.changes.flatMap(({ steps }) => steps),
    track,
  );
  return resolved;
}
