import { describe, expect, it } from 'vitest';
import { readGiven } from '../src/agent/shared/answer';

const changesIn = (raw: string) => readGiven(raw, { plainly: (text) => text })?.changes;

describe('an answer that isn’t the JSON it was to be', () => {
  const read = (raw: string) => readGiven(raw, { plainly: (text) => text });

  it('is read by its labels', () => {
    const plain =
      'think: You want the sum.\n\nsay: It is 48,000 a year (¶9).\nNothing else is due.\n\nchanges: []\nread: ["3": "¶8"]\nnext: false\nmore:';
    expect(read(plain)).toMatchObject({
      ...{ think: 'You want the sum.', changes: [], read: [] },
      say: 'It is 48,000 a year (¶9).\nNothing else is due.',
    });
    expect(read(plain)).not.toHaveProperty('more');
    const edit = { op: 'edit', p: 2, find: 'a', with: 'b' };
    expect(
      read(`**think**: You want b.\n\n**say**：Done.\n\n**changes**: [${JSON.stringify(edit)}]`),
    ).toMatchObject({ think: 'You want b.', say: 'Done.', changes: [edit] });
    // Words that only begin like that are an answer.
    expect(read('Think: it over, and say so.')?.say).toBe('Think: it over, and say so.');
  });

  it('doesn’t repeat to the person what is noted for the model', () => {
    const say = 'It is due in May.\n\n[No changes were made to the document.]';
    expect(read(JSON.stringify({ say, changes: [] }))?.say).toBe('It is due in May.');
    expect(read(say)?.say).toBe('It is due in May.');
  });
});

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
