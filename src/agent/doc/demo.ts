import { t } from '../../i18n';

const fixed = () =>
  t('\n\n*固定演示内容，未调用模型。*', '\n\n*Fixed demo content. No model was called.*');
const QUESTION =
  /[?？]|吗|什么|哪|为什么|怎么|^\s*(?:what|why|how|which|where|who|when|is|are|does|do)\b/i;
const SUMMARY = /摘要|总结|概括|开头|\b(?:summar\w*|overview|at the top)\b/i;

/**
 * What the browser demo's model answers, without a model: fixed changes of the sample document for
 * a request, and an answer for a question. The document stays in the language it was opened in, so
 * its words are those that the model was shown.
 */
export function demoDocAnswer(words: string, shown = ''): string {
  /** The paragraph with some words, by number. */
  const at = (...some: string[]) => {
    const line = shown
      .split('\n')
      .find((one) => /^¶\d+ /.test(one) && some.some((own) => one.includes(own)));
    return Number(/^¶(\d+)/.exec(line ?? '')?.[1] ?? 0);
  };
  const has = (some: string) => shown.includes(some);
  const complex = has('跨团队项目验收报告') || has('Cross-team project acceptance report');
  const english = has('Quarterly review') || has('Cross-team project acceptance report');
  const own = (zh: string, en: string) => (english ? en : zh);
  const answer = (think: string, say: string, changes: object[] = []) =>
    JSON.stringify({ think, say: say + fixed(), changes });

  if (QUESTION.test(words) && !SUMMARY.test(words))
    return complex
      ? answer(
          t(
            '你想知道还差什么，不是要改文档，所以只回答。',
            'You want to know what is missing, not to change the document, so I only answer.',
          ),
          t(
            `48 项检查里还有 6 项没有关闭：4 项需要复核，2 项等待外部资料（¶${at('48')}）。通过率是 42 ÷ 48，即 87.5%（¶${at('87.5%')}）。`,
            `6 of the 48 checks are still open: four need review, and two await external documents (¶${at('48')}). The pass rate is 42 ÷ 48, or 87.5% (¶${at('87.5%')}).`,
          ),
        )
      : answer(
          t(
            '你问的是还没完成的事，“待解决”一节里就有，不用改文档。',
            'You ask what isn’t done yet. The section “Open points” says it, and nothing has to change.',
          ),
          t(
            `还有两件事：入门指南的英文版还没完成（¶${at('英文版', 'French')}），两个客户还在用旧表单（¶${at('旧表单', 'old form')}）。`,
            `Two things: the onboarding guide isn’t available in French yet (¶${at('英文版', 'French')}), and two customers still use the old form (¶${at('旧表单', 'old form')}).`,
          ),
        );

  if (SUMMARY.test(words)) {
    const text = complex
      ? own(
          '48 项检查中 42 项通过，通过率 87.5%。4 项需要复核，2 项等待外部资料，全部关闭并复核后再决定是否上线。',
          'Of 48 checks, 42 passed, a rate of 87.5%. Four need review and two await external documents. The decision on the release follows once all of them are closed.',
        )
      : own(
          '客户反馈的平均响应时间从 24 小时缩短至 8 小时，新版入门指南已上线。指南的英文版和旧表单的更换还没有完成。',
          'The average response time for customer feedback fell from 24 hours to 8 hours, and the new onboarding guide is out. Its French version and the switch from the old form are still open.',
        );
    return answer(
      t(
        '摘要要放在标题后面，写最重要的结果和还没完成的事，数字都来自原文。',
        'A summary goes right after the title: the main results and what is still open, with the figures of the text.',
      ),
      t(
        '我在标题后面加了一段摘要，写了主要结果和还没完成的事。请看看重点对不对。',
        'I added a summary after the title, with the main results and what is still open. Please check whether that is what matters most.',
      ),
      [{ op: 'insert', after: 1, text: `# ${own('摘要', 'Summary')}\n\n${text}` }],
    );
  }

  if (complex)
    return answer(
      t(
        '这份报告没有错别字。第一段的长句可以更好读，关键的通过率可以突出。',
        'There are no spelling mistakes. The first sentence can be easier to read, and the pass rate can stand out.',
      ),
      t(
        '我把第一段里的长句拆清楚了，并把通过率 87.5% 加粗。其他内容没有动。',
        'I made the first sentence easier to read and put the pass rate of 87.5% in bold. Everything else is as it was.',
      ),
      [
        {
          ...{ op: 'edit', p: at('48') },
          find: own(
            '项目分为需求梳理、数据迁移、使用培训和交付验收四个阶段。',
            'This fictional project covers requirements, data migration, training, and acceptance.',
          ),
          with: own(
            '项目有四个阶段：需求梳理、数据迁移、使用培训和交付验收。',
            'This fictional project has four stages: requirements, data migration, training, and acceptance.',
          ),
        },
        { op: 'format', on: '87.5%', bold: true },
      ],
    );
  return answer(
    t(
      '我逐段看了一遍：有一个重复的词、一个错字，还有一行标题只是加粗的普通文字。只改这些，其余保持原样。',
      'I went through every paragraph: one word comes twice, one is misspelled, and one heading is only bold text. I put those right and leave the rest as it is.',
    ),
    t(
      '我改了一个重复的词和一个错字，并把“下一步”设成了和其他标题一样的样式。',
      'I corrected a word that came twice and a misspelled one, and “Next steps” is a heading like the others now.',
    ),
    [
      { op: 'edit', p: at('的的', 'is is'), find: own('的的', 'is is'), with: own('的', 'is') },
      {
        ...{ op: 'edit', p: at('客戶', 'costumer') },
        ...{ find: own('客戶', 'costumer'), with: own('客户', 'customer') },
      },
      { op: 'style', p: at('下一步', 'Next steps'), style: 'Heading 1' },
    ].filter(({ p }) => p > 0),
  );
}
