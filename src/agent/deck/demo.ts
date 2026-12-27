import { t } from '../../i18n';

/**
 * What the browser demo's model answers, without a model: a fixed change of the sample slides
 * for a request, and an answer for a question.
 */
export function demoAnswer(words: string): string {
  if (/[?？]|吗|什么|哪|为什么|怎么|\b(?:what|why|how|which|where|who)\b/i.test(words))
    return JSON.stringify({
      say: t(
        '这份演示稿有 3 页：季度业务回顾、增长与挑战、下季度行动。最重要的变化是客户响应时间从 24 小时缩短到 8 小时（第 1 页）。\n\n*固定演示内容，未调用模型。*',
        'The deck has 3 slides: a quarterly review, growth and challenges, and next quarter’s actions. The main change is the response time, down from 24 hours to 8 (slide 1).\n\n*Fixed demo content. No model was called.*',
      ),
      changes: [],
    });
  return JSON.stringify({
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
