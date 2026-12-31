import { describe, expect, it } from 'vitest';
import { aligned } from '../src/document/align';
import { memoryDocument, type Given } from '../src/document/memory';

const numbers = (before: Given[], now: Given[]) => {
  const [a, b] = [before, now].map((given) => memoryDocument(given).info().paragraphs);
  const { numbers: found, edited } = aligned(a, b);
  return { found: [...found].sort(([x], [y]) => x - y), edited: [...edited].sort((x, y) => x - y) };
};

describe('which paragraph is which', () => {
  it('finds all of them again when nothing has changed, and those after new ones', () => {
    expect(numbers(['A', 'B', ''], ['A', 'B', ''])).toEqual({
      found: [
        [1, 1],
        [2, 2],
        [3, 3],
      ],
      edited: [],
    });
    expect(numbers(['A', 'B', 'C'], ['New', 'A', 'C']).found).toEqual([
      [1, 2],
      [3, 3],
    ]);
  });

  it('knows one whose words have changed by its place, or by what is left of them', () => {
    expect(numbers(['A', 'Two words', 'C'], ['A', 'Other words', 'C'])).toMatchObject({
      edited: [2],
    });
    const { found, edited } = numbers(
      ['A', 'We open two shops in May.', 'C'],
      ['A', 'Something new.', 'We open three shops in May.', 'C'],
    );
    expect([found[1], edited]).toEqual([[2, 3], [2]]);
    expect(numbers(['A', 'B', 'C'], ['A', 'x', 'y', 'C']).found).toHaveLength(2);
  });

  it('takes only those for the same that are alike, where it is asked to', () => {
    const [before, now] = [
      ['A', 'Said by Ann.', 'We open two shops in May.', 'C'],
      ['A', 'The end.', 'We open three shops in May.', 'C'],
    ].map((given) => memoryDocument(given).info().paragraphs);
    expect([...aligned(before, now).edited]).toEqual([2, 3]);
    const { numbers: found, edited } = aligned(before, now, true);
    expect([[...found.keys()].sort(), [...edited]]).toEqual([[1, 3, 4], [3]]);
  });

  it('knows a cell by its row and column, whatever is written into it', () => {
    const table = (...rows: string[][]) => ['Before', rows, 'After'] as Given[];
    const { found, edited } = numbers(table(['Item', 'Cost'], ['Rent', '10'], ['Staff', '20']), [
      'New',
      ...table(['Thing', 'Cost'], ['Rent', '10'], ['Power', '5'], ['Staff', '25']),
    ]);
    expect(found).toEqual([
      ...[
        [1, 2],
        [2, 3],
        [3, 4],
        [4, 5],
        [5, 6],
        [6, 9],
        [7, 10],
        [8, 11],
      ],
    ]);
    expect(edited).toEqual([2, 7]);
  });
});
