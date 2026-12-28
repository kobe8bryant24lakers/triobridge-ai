// Answers as models give them. The broken ones here are from a small open model, word for word or
// nearly: too many closing brackets, a missing opening one, quotes and line breaks in a text.
import { describe, expect, it } from 'vitest';
import { readAnswer } from '../src/agent/deck/answer';

const changesOf = (raw: string) => readAnswer(raw)?.changes as { op: string }[];

describe('the model’s answer', () => {
  it('is read as it was asked for, with or without text around it', () => {
    const raw = JSON.stringify({
      say: 'Shorter now.',
      changes: [{ op: 'delete', slides: [2] }],
      read: [3, '4', 'all'],
      more: 'slides 5 to 8',
    });
    const answer = readAnswer(`Here it is:\n\`\`\`json\n${raw}\n\`\`\`\nAnything else?`)!;
    expect(answer).toMatchObject({
      say: 'Shorter now.',
      changes: [{ op: 'delete', slides: [2] }],
      read: [3, 4],
      more: 'slides 5 to 8',
      broken: [],
    });
  });

  it('may be plain words', () => {
    expect(readAnswer('The deck has nine slides.')).toMatchObject({
      say: 'The deck has nine slides.',
      changes: [],
    });
    expect(readAnswer('  ')).toBeUndefined();
  });

  it('keeps every operation when brackets are closed too early', () => {
    const raw = `{
"say": "整份重做了。",
"changes": [
{"op": "rebuild", "slides": [3], "as": [
{"title": "收入连续增长", "layout": "metrics", "metrics": [
{"label": "Q1 收入", "value": "10 万", "detail": "成本 7 万"}
]}
]}
]}
,
{"op": "rebuild", "slides": [4], "as": [
{"title": "三个问题", "layout": "bullets", "bullets": ["出餐慢"]}
]}
]},
{"op": "add", "after": 5, "as": [
{"title": "核心结论", "layout": "statement"}
]}
]}
}`;
    expect(changesOf(raw).map(({ op }) => op)).toEqual(['rebuild', 'rebuild', 'add']);
    expect(readAnswer(raw)!.say).toBe('整份重做了。');
  });

  it('puts a missing bracket in before the next object of a list', () => {
    const raw =
      '{"say":"好了。","changes":[{"op":"rebuild","slides":[1,2],"as":[{"layout":"statement","title":"增长"},"layout":"metrics","metrics":[{"label":"会员","value":"42%"}]},{"layout":"statement","title":"痛点"}]},{"op":"delete","slides":[6]}],"more":""}';
    expect(changesOf(raw)).toEqual([
      {
        op: 'rebuild',
        slides: [1, 2],
        as: [
          { layout: 'statement', title: '增长' },
          { layout: 'metrics', metrics: [{ label: '会员', value: '42%' }] },
          { layout: 'statement', title: '痛点' },
        ],
      },
      { op: 'delete', slides: [6] },
    ]);
    expect(readAnswer(raw)!.more).toBeUndefined();
  });

  it('ends an operation where the next one begins', () => {
    const raw =
      '{"say":"好了。","changes":[{"op":"rebuild","slides":[4],"as":[{"title":"三个问题","layout":"comparison","columns":[{"heading":"效率","bullets":["出餐慢"]}]},{"op":"rebuild","slides":[5],"as":[{"title":"计划","layout":"process","steps":[{"title":"加人","detail":"早高峰"}]}]},{"op":"style","slides":"all","size":24}]}';
    expect(changesOf(raw).map(({ op }) => op)).toEqual(['rebuild', 'rebuild', 'style']);
    expect((changesOf(raw)[0] as unknown as { as: object[] }).as).toHaveLength(1);
    expect(readAnswer(raw)!.broken).toEqual([]);
  });

  it('takes quotes, line breaks and commas where JSON has none', () => {
    const raw = `{"say":"标题改成了"更快"，
正文没有动。","changes":[{"op":"set","slide":1,"object":"2","text":"He said "yes" twice","bold":True,},]}`;
    const answer = readAnswer(raw)!;
    expect(answer.say).toBe('标题改成了"更快"，\n正文没有动。');
    expect(answer.changes).toEqual([
      { op: 'set', slide: 1, object: '2', text: 'He said "yes" twice', bold: true },
    ]);
  });

  it('says which operation can’t be read, and keeps the others', () => {
    const { changes, broken } = readAnswer(
      '{"say":"Done.","changes":[{"op":"set","slide":1,"object":"2","text":Shorter},{"op":"delete","slides":[3]}]',
    )!;
    expect(changes).toEqual([{ op: 'delete', slides: [3] }]);
    expect(broken).toHaveLength(1);
    expect(broken[0]).toContain('Shorter');
  });

  it('reads nothing from an answer that was cut off in the middle of a change', () => {
    const { changes, broken } = readAnswer(
      '{"say":"Done.","changes":[{"op":"set","slide":1,"object":"2","text":"Short',
    )!;
    expect(changes).toEqual([]);
    expect(broken).toHaveLength(1);
  });

  it('gives slides that ended up among the operations back to the one before them', () => {
    // The list of slides was closed after the first one.
    const raw =
      '{"say":"All nine are clearer.","changes":[{"op":"rebuild","slides":"all","as":[{"title":"Coffee House","layout":"cover"}]},{"title":"Revenue","layout":"chart","chart":{"type":"column","categories":["Q1"],"series":[{"name":"Revenue","values":[10]}]}}]},{"title":"Costs","layout":"statement"}]},{"op":"delete","slides":[4]}]},{"read":[],"more":""}';
    const [rebuild, gone] = changesOf(raw) as unknown as { op: string; as: { title: string }[] }[];
    expect(rebuild.as.map(({ title }) => title)).toEqual(['Coffee House', 'Revenue', 'Costs']);
    expect(gone.op).toBe('delete');
    // The same in JSON that is right as such.
    const valid = JSON.stringify({
      say: 'Two slides.',
      changes: [
        { op: 'add', after: 1, as: { title: 'One', layout: 'statement' } },
        { title: 'Two', layout: 'statement' },
      ],
    });
    expect(changesOf(valid)).toEqual([
      {
        op: 'add',
        after: 1,
        as: [
          { title: 'One', layout: 'statement' },
          { title: 'Two', layout: 'statement' },
        ],
      },
    ]);
  });

  it('gives no slide to an operation that it isn’t from', () => {
    const raw =
      '{"say":"Done.","changes":[{"op":"add","after":1,"as":[{"title":"One","layout":"statement"}]},{"op":"rebuild","slides":[2],"as":[{"title":"Two",,"layout":statement}]},{"title":"Three","layout":"statement"}]}';
    const answer = readAnswer(raw)!;
    expect(answer.changes).toEqual([
      { op: 'add', after: 1, as: [{ title: 'One', layout: 'statement' }] },
    ]);
    expect(answer.broken).toHaveLength(1);
    // Without any operation it stays, to be refused with a reason.
    const [lost] = changesOf('{"say":"Done.","changes":[{"title":"Three","layout":"statement"}]}');
    expect(lost).toEqual({ title: 'Three', layout: 'statement' });
  });

  it('speaks to the person where the model speaks of the user', () => {
    const thought = (think: string) => readAnswer(JSON.stringify({ think, say: '-' }))!.think;
    expect(thought('用户希望把标题改成结论。用户增长是第 2 页的重点。')).toBe(
      '您希望把标题改成结论。用户增长是第 2 页的重点。',
    );
    expect(thought('The user wants a shorter slide. The user base grew.')).toBe(
      'You want a shorter slide. The user base grew.',
    );
    expect(thought('The user is asking for a chart.')).toBe('You are asking for a chart.');
    expect(thought('The user asked for a chart.')).toBe('You asked for a chart.');
    expect(thought('The user’s request is about slide 2.')).toBe('Your request is about slide 2.');
    expect(thought('用户增长放缓，所以第 2 页先说原因。')).toBe(
      '用户增长放缓，所以第 2 页先说原因。',
    );
  });

  it('leaves the names of operations out of what the person reads', () => {
    const read = (text: string) => {
      const { think, say } = readAnswer(JSON.stringify({ think: text, say: text }))!;
      expect(say).toBe(think);
      return think;
    };
    for (const [said, plain] of [
      ['我将使用 set 操作调整它们的位置。', '我将调整它们的位置。'],
      ['我会使用 undo 功能撤销上一次修改。', '我会撤销上一次修改。'],
      ["通过 'replace' 操作来统一叫法。", '统一叫法。'],
      [
        'I will change all 9 slides using the background and style operations.',
        'I will change all 9 slides.',
      ],
      ['I will use the background operation to take it away.', 'I will take it away.'],
      // Words that only look like them.
      [
        'Add a set of three cards in the same style.',
        'Add a set of three cards in the same style.',
      ],
      ['把这三个操作步骤写清楚。', '把这三个操作步骤写清楚。'],
    ])
      expect(read(said)).toBe(plain);
  });

  it('is none when nothing in it can be read', () => {
    expect(readAnswer('{"title": oops')).toBeUndefined();
    expect(readAnswer('{"slides":[1,2]}')).toBeUndefined();
  });
});
