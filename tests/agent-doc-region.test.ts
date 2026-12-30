import { describe, expect, it } from 'vitest';
import { applyChanges } from '../src/agent/doc/apply';
import { readDocument } from '../src/agent/doc/read';
import { regionAfter, regionIn } from '../src/agent/doc/region';
import type { Only } from '../src/agent/doc/desk';
import { asked, documentWith } from './helpers/document';

const long = 'The Supplier delivers the goods within 14 days.';
const region = (at: number, from: number, to: number, last = at): Only => ({
  ...{ from: { at, offset: from }, to: { at: last, offset: to } },
});
/** The region after some operations in it. */
async function after(only: Only, ...operations: object[]) {
  const doc = documentWith(['# Terms', long, 'Second.', 'Third.', 'The end.']);
  const { changes } = await asked(doc, operations, { only });
  expect(changes.length).toBeGreaterThan(0);
  const { rounds } = await applyChanges(doc, changes, await readDocument(doc), { track: false });
  return rounds.reduce<Only | undefined>((own, round) => own && regionAfter(own, round), only);
}

describe('the text that may change', () => {
  it('grows and shrinks with its words', async () => {
    const from = long.indexOf('the goods');
    const only = region(2, from, from + 9);
    expect(await after(only, { op: 'edit', p: 2, find: 'the goods', with: 'goods' })).toEqual(
      region(2, from, from + 5),
    );
  });

  it('has what is new in it, and not what went', async () => {
    const only = region(2, 0, 7, 3);
    expect(await after(only, { op: 'insert', after: 3, text: 'New.\n\nMore.' })).toEqual(
      region(2, 0, 5, 5),
    );
    expect(await after(only, { op: 'delete', p: 2 })).toEqual(region(2, 0, 7));
    expect(await after(only, { op: 'delete', p: '2-3' })).toBeUndefined();
    expect(
      await after(only, { op: 'insert', after: 3, text: 'New.' }, { op: 'delete', p: '2-3' }),
    ).toEqual(region(2, 0, 4));
  });

  it('is where its paragraphs are in a later read', () => {
    const paragraphs = documentWith(['One', 'Two', 'Three', 'Four', 'Five']).info().paragraphs;
    const numbers = new Map([
      [1, 2],
      [2, 3],
      [3, 4],
    ]);
    expect(regionIn(region(2, 1, 4, 3), numbers, paragraphs)).toEqual(region(3, 1, 4, 4));
    // Its last paragraph isn't what it was: what is left of the region ends before it.
    expect(regionIn(region(3, 1, 2, 4), numbers, paragraphs)).toEqual(region(4, 1, 4));
    expect(regionIn(region(4, 1, 2, 5), numbers, paragraphs)).toBeUndefined();
  });
});
