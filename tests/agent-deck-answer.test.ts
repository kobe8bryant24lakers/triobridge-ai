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

  it('is none when nothing in it can be read', () => {
    expect(readAnswer('{"title": oops')).toBeUndefined();
    expect(readAnswer('{"slides":[1,2]}')).toBeUndefined();
  });
});
