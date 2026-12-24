import { beforeEach, describe, expect, it, vi } from 'vitest';
import { ModelError } from '../src/core/model-client';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { askAboutSlides, type EditAnswer } from '../src/presentation/edit-asking';
import { editMessages } from '../src/presentation/editing';
import type { MaterialContext, PresentationSnapshot } from '../src/presentation/types';

const NO_FILES: MaterialContext = { materials: [], includeImages: false };
let snapshot: PresentationSnapshot;
beforeEach(async () => {
  setUiLanguage('zh-CN');
  snapshot = await createDemoPresentation(() => {}).read('all');
});

const size = (shapeId: string, fontSize = 24, slideId = 'demo-1') => ({
  slideId,
  shapeId,
  fontSize,
});
const reply = (changes: unknown[], more: object = {}) =>
  JSON.stringify({ summary: '统一字号', changes, ...more });
/** The same reply, stopped by the service `at` characters before its end. */
const cut = (text: string, at = 12) =>
  new ModelError('模型输出被长度限制截断。', 'response', undefined, false, text.slice(0, -at));

/** Asks with these answers in turn: a text, or an error to throw. */
function ask(
  answers: (string | Error)[],
  {
    answer = { readings: [] },
    parts = [snapshot],
    only,
    base,
  }: {
    answer?: EditAnswer;
    parts?: PresentationSnapshot[];
    only?: string[];
    base?: (messages: ChatMessage[]) => ChatMessage[];
  } = {},
) {
  const asked: ChatMessage[][] = [];
  const steps: string[] = [];
  const request = vi.fn(async (messages: ChatMessage[]) => {
    asked.push(messages);
    const next = answers.shift();
    if (next === undefined) throw new Error('asked once too often');
    if (typeof next !== 'string') throw next;
    return next;
  });
  const reading = askAboutSlides(parts, answer, {
    label: '修改幻灯片',
    only,
    messages: (part, note) => {
      const messages = editMessages(NO_FILES, part, '统一字号', note, only);
      return base ? base(messages) : messages;
    },
    request,
    signal: new AbortController().signal,
    progress: (step) => steps.push(step),
  });
  return { reading, asked, steps, request };
}

describe('a reply that is longer than the model writes at once', () => {
  it('is gone on with: what was finished is kept, and the rest is asked for', async () => {
    const { reading, asked, steps } = ask([
      cut(reply([size('title'), size('body-1'), size('body-2')])),
      reply([size('body-2'), size('body-3')], { summary: '其余改动' }),
    ]);
    expect(await reading).toEqual({
      proposal: {
        summary: '统一字号',
        changes: [size('title'), size('body-1'), size('body-2'), size('body-3')],
      },
      omitted: [],
    });
    const [first, second] = asked;
    // The same question, the finished part as valid JSON, and the request to go on.
    expect(second.slice(0, 2)).toEqual(first);
    expect(second.map(({ role }) => role)).toEqual(['system', 'user', 'assistant', 'user']);
    expect(JSON.parse(String(second[2].content))).toEqual({
      summary: '统一字号',
      changes: [size('title'), size('body-1')],
    });
    expect(second[3].content).toMatch(/长度上限.*只返回还没有写出的部分/);
    expect(steps).toEqual(['修改幻灯片，已收到 2 项改动']);
  });

  it('is gone on with as often as it takes', async () => {
    const { reading, steps } = ask([
      cut(reply([size('title'), size('body-1')])),
      cut(reply([size('body-1'), size('body-2')])),
      cut(reply([size('body-2'), size('body-3')])),
      reply([size('body-3')]),
    ]);
    expect((await reading)!.proposal.changes.map(({ shapeId }) => shapeId)).toEqual([
      'title',
      'body-1',
      'body-2',
      'body-3',
    ]);
    expect(steps).toEqual([1, 2, 3].map((n) => `修改幻灯片，已收到 ${n} 项改动`));
  });

  it('may stop in the page edits or in the order, which come after the changes', async () => {
    const white = (slideId: string) => ({
      kind: 'background',
      slideId,
      fill: { kind: 'solid', color: '#FFFFFF' },
    });
    const slideOrder = ['demo-3', 'demo-1', 'demo-2'];
    const whole = reply([size('title')], {
      actions: [white('demo-1'), white('demo-2')],
      slideOrder,
    });
    const inActions = ask([
      cut(whole, whole.length - whole.indexOf('"demo-2"')),
      // It says one of them again.
      reply([], { actions: [white('demo-1'), white('demo-2')], slideOrder }),
    ]);
    expect(await inActions.reading).toEqual({
      proposal: {
        summary: '统一字号',
        changes: [size('title')],
        actions: [white('demo-1'), white('demo-2')],
        slideOrder,
      },
      omitted: [],
    });
    const inOrder = ask([cut(whole, 8), reply([], { slideOrder })]);
    expect(await inOrder.reading).toMatchObject({
      proposal: { actions: [white('demo-1'), white('demo-2')], slideOrder },
      omitted: [],
    });
  });

  it('reads one in a code block, with brackets and quotes in its words', async () => {
    const text = { slideId: 'demo-1', shapeId: 'title', text: '他说 "好]}" \\ 然后 {走} 了' };
    const { reading, asked } = ask([
      cut('```json\n' + reply([text, size('body-1')])),
      reply([size('body-1')]),
    ]);
    expect((await reading)!.proposal.changes).toEqual([text, size('body-1')]);
    expect(JSON.parse(String(asked[1][2].content)).changes).toEqual([text]);
  });

  it('shows what came when the model gets no further, and says that some is missing', async () => {
    const some = reply([size('title'), size('body-1'), size('body-2')]);
    const got = { summary: '统一字号', changes: [size('title'), size('body-1')] };
    // The same again; the middle of a JSON; and a service that refuses the longer question.
    for (const next of [
      cut(some),
      ',{"slideId":"demo-1","shapeId":"body-2","fontSize":24}]}',
      new ModelError('服务拒绝了请求。', 'response', 400),
    ]) {
      const { reading, request } = ask([cut(some), next]);
      expect(await reading).toEqual({ proposal: got, omitted: [], unfinished: true });
      expect(request).toHaveBeenCalledTimes(2);
    }
  });

  it('is an error, as before, when nothing in it was finished', async () => {
    for (const text of [
      '',
      '{"summary":"统',
      '{"summary":"统一","changes":[{"slideId":"demo-1"',
      '好的',
    ]) {
      const error = new ModelError('模型输出被长度限制截断。', 'response', undefined, false, text);
      await expect(ask([error]).reading).rejects.toBe(error);
    }
  });

  it('isn’t gone on with for ever', async () => {
    // A model that makes up new objects and never comes to an end.
    let n = 0;
    const endless = Array.from({ length: 60 }, () =>
      cut(reply([size(`made-up-${n++}`), size(`made-up-${n++}`), size('title')])),
    );
    const { reading, request } = ask([cut(reply([size('title'), size('body-1')])), ...endless]);
    expect(await reading).toMatchObject({
      proposal: { changes: [size('title')] },
      unfinished: true,
    });
    expect(request.mock.calls.length).toBeLessThan(20);
  });

  it('keeps to the selected objects, and counts the others once', async () => {
    const { reading } = ask(
      [
        cut(reply([size('body-1'), size('title'), size('body-2')])),
        reply([size('body-2'), size('title')]),
      ],
      { parts: [{ ...snapshot, slides: [snapshot.slides[0]] }], only: ['body-1', 'body-2'] },
    );
    expect(await reading).toEqual({
      proposal: { summary: '统一字号', changes: [size('body-1'), size('body-2')] },
      omitted: [],
      outside: 1,
    });
  });

  it('makes room in a long conversation by leaving out its oldest turns', async () => {
    const turns: ChatMessage[] = Array.from({ length: 7 }, (_, i) => [
      { role: 'assistant' as const, content: `draft ${i + 1}` },
      { role: 'user' as const, content: `request ${i + 1}` },
    ]).flat();
    const { reading, asked } = ask(
      [cut(reply([size('title'), size('body-1')])), reply([size('body-1')])],
      { base: (messages) => [...messages, ...turns] },
    );
    await reading;
    // The shared service takes 16 messages.
    expect(asked[0]).toHaveLength(16);
    expect(asked[1]).toHaveLength(16);
    expect(asked[1].slice(0, 2)).toEqual(asked[0].slice(0, 2));
    expect(asked[1][2].content).toBe('draft 2');
    expect(asked[1][13].content).toBe('request 7');
  });
});

describe('a run that failed on the way', () => {
  it('goes on from what a cut reply had finished', async () => {
    const answer: EditAnswer = { readings: [] };
    const lost = new ModelError('网络中断', 'network');
    const first = ask([cut(reply([size('title'), size('body-1')])), lost], { answer });
    await expect(first.reading).rejects.toBe(lost);
    const again = ask([reply([size('body-1')])], { answer });
    expect((await again.reading)!.proposal.changes).toEqual([size('title'), size('body-1')]);
    expect(again.asked[0]).toHaveLength(4);
  });

  it('counts the parts that are done with the one that is cut', async () => {
    const [one, two, three] = snapshot.slides;
    const parts = [
      { ...snapshot, slides: [one, two] },
      { ...snapshot, slides: [three] },
    ];
    const title = (slideId: string) => size('title', 30, slideId);
    const { reading, asked, steps } = ask(
      [
        reply([title('demo-1'), title('demo-2')]),
        cut(reply([title('demo-3'), size('body-3', 20, 'demo-3')])),
        cut(reply([title('demo-3')]), 5),
      ],
      { parts },
    );
    expect(await reading).toEqual({
      proposal: {
        summary: '统一字号',
        changes: [title('demo-1'), title('demo-2'), title('demo-3')],
      },
      omitted: [],
      unfinished: true,
    });
    expect(steps).toEqual([
      '处理第 1–2 页（共 3 页）',
      '处理第 3 页（共 3 页）',
      '处理第 3 页（共 3 页），已收到 3 项改动',
    ]);
    // A part that is gone on with is still told what the first one did.
    expect(JSON.parse(String(asked[2][1].content)).request.earlier.summary).toBe('统一字号');
  });
});

it('asks in English too', async () => {
  setUiLanguage('en');
  const { reading, asked, steps } = ask([
    cut(reply([size('title'), size('body-1')])),
    reply([size('body-1')]),
  ]);
  await reading;
  expect(asked[1][3].content).toMatch(/length limit.*only the part you haven’t written/s);
  expect(steps).toEqual(['修改幻灯片, 1 change so far']);
});
