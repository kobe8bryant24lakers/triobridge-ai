import { t } from '../../i18n';

/**
 * What the browser demo's model answers, without a model: a fixed change of the sample slides
 * for a request, and an answer for a question. In the sample with three boxes selected, the
 * change is about them.
 */
export function demoAnswer(words: string, objects: string[] = []): string {
  if (/[?？]|吗|什么|哪|为什么|怎么|\b(?:what|why|how|which|where|who)\b/i.test(words))
    return JSON.stringify({
      think: t(
        '你想知道这份稿子讲了什么，不是要改它，所以只回答。',
        'You want to know what the deck says, not to change it, so I only answer.',
      ),
      say: t(
        '这份演示稿有 3 页：季度业务回顾、增长与挑战、下季度行动。最重要的变化是客户响应时间从 24 小时缩短到 8 小时（第 1 页）。\n\n*固定演示内容，未调用模型。*',
        'The deck has 3 slides: a quarterly review, growth and challenges, and next quarter’s actions. The main change is the response time, down from 24 hours to 8 (slide 1).\n\n*Fixed demo content. No model was called.*',
      ),
      changes: [],
    });
  if (objects.length)
    return JSON.stringify({
      think: t(
        '你选中了几个文本框，所以只改它们。蓝底配白字，对比最清楚。',
        'You selected some boxes, so I change only those. White on blue reads best.',
      ),
      say: t(
        `我把选中的 ${objects.length} 个文本框改成了蓝底白字，其他内容没有动。\n\n*固定演示内容，未调用模型。*`,
        `I made the ${objects.length} selected boxes blue with white text and left everything else alone.\n\n*Fixed demo content. No model was called.*`,
      ),
      changes: objects.map((object) => ({
        op: 'set',
        slide: 1,
        object,
        fill: '#2447A8',
        color: '#FFFFFF',
      })),
    });
  return JSON.stringify({
    think: t(
      '第 1 页的标题只说了主题，看不出结论。最重要的是响应时间缩短了，所以把它写进标题，第一个要点也跟着精简。',
      'The title of slide 1 names its topic, not its message. What matters most is the shorter response time, so that goes into the title, and the first point gets shorter, too.',
    ),
    say: t(
      '我把第 1 页的标题改成了这一页的结论，并精简了第一个要点。\n\n*固定演示内容，未调用模型。*',
      'I turned the title of slide 1 into its message and shortened the first point.\n\n*Fixed demo content. No model was called.*',
    ),
    changes: [
      {
        op: 'set',
        slide: 1,
        object: 'title',
        text: t('响应时间从 24 小时缩短到 8 小时', 'Response time fell from 24 hours to 8'),
      },
      {
        op: 'set',
        slide: 1,
        object: 'body-1',
        text: t('客户更快得到答复：24 小时 → 8 小时', 'Customers hear back sooner: 24 → 8 hours'),
      },
    ],
  });
}
