import { describe, expect, it } from 'vitest';
import { readGiven } from '../src/agent/shared/answer';

const changesIn = (raw: string) => readGiven(raw, { plainly: (text) => text })?.changes;

describe('two operations that a model put into one object', () => {
  const insert = { op: 'insert', after: 1, text: '## Summary\n\nTwo shops, "small" ones.' };
  const remove = { op: 'delete', p: '2-5' };
  const style = { op: 'style', p: 1, style: 'Title' };
  const inside = (one: object) => JSON.stringify(one).slice(1, -1);

  it('are two: JSON would only keep the name of the second', () => {
    const raw = `{"say":"Done.","changes":[{${inside(insert)},${inside(remove)}},${JSON.stringify(style)}]}`;
    expect(changesIn(raw)).toEqual([insert, remove, style]);
    // Three of them, and with a line for each.
    const three = `{"say":"Done.","changes":[{${inside(insert)},\n  ${inside(remove)} ,\n  ${inside(style)}}]}`;
    expect(changesIn(three)).toEqual([insert, remove, style]);
  });

  it('are found in an answer that isn’t JSON as a whole as well', () => {
    const raw = `{"say":"Done.","changes":[{${inside(insert)},${inside(remove)}},${JSON.stringify(style)}]]}`;
    expect(changesIn(raw)).toEqual([insert, remove, style]);
  });

  it('are left alone where one has a name of its own, or a text only speaks of it', () => {
    const nested = {
      op: 'format',
      rules: [
        { op: '>', value: 5 },
        { op: '<', value: 1 },
      ],
    };
    const text = { op: 'insert', text: 'Write "op": "delete" in the request.' };
    expect(changesIn(JSON.stringify({ say: 'x', changes: [nested, text] }))).toEqual([
      nested,
      text,
    ]);
  });
});
