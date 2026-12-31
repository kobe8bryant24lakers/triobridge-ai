import { t } from '../../i18n';

const fixed = () =>
  t('\n\n*固定演示内容，未调用模型。*', '\n\n*Fixed demo content. No model was called.*');

/**
 * What the browser demo's model answers, without a model: a fixed change of the sample workbook
 * for a request, and an answer for a question. The workbook stays in the language it was opened
 * in, so its names are those that the model was shown.
 */
export function demoBookAnswer(words: string, shown = ''): string {
  const has = (...names: string[]) => names.some((name) => shown.includes(name));
  const complex = has('区域运营演示', 'Regional Operations Demo');
  const english = has('Sales Summary', 'Regional Operations Demo');
  const named = (zh: string, en: string) => (english ? en : zh);
  const question =
    /[?？]|吗|什么|哪|为什么|怎么|检查|分析|\b(?:what|why|how|which|where|who|check|analy\w*)\b/i.test(
      words,
    );
  if (complex) {
    const sheet = named('区域运营演示', 'Regional Operations Demo');
    if (question)
      return JSON.stringify({
        think: t(
          '你想知道表里有什么，不是要改它，所以只回答。',
          'You want to know what the table holds, not to change it, so I only answer.',
        ),
        say:
          t(
            `表格有 48 行：12 个月、4 个区域。第一行收入 1,200，成本 800（'${sheet}'!D2）。备注里有空值和换行，这是示例故意留的。`,
            `The table has 48 rows: 12 months and 4 regions. The first one shows 1,200 in revenue and 800 in cost ('${sheet}'!D2). Blanks and line breaks in the notes are there on purpose.`,
          ) + fixed(),
        changes: [],
      });
    const to = t('按区域汇总', 'By region');
    return JSON.stringify({
      think: t(
        '48 行按月份排，看不出哪个区域好。按区域汇总，再用柱形图比较，就清楚了。',
        '48 rows by month don’t show which region does best. Sums by region and a column chart do.',
      ),
      say:
        t(
          `我按区域汇总了收入，放在新工作表“${to}”里，并画了一张柱形图。原来的表没有动。`,
          `I summed up the revenue by region on a new sheet, “${to}”, with a column chart beside it. The table is as it was.`,
        ) + fixed(),
      changes: [
        {
          ...{ op: 'summarize', from: sheet, by: named('区域', 'Region') },
          ...{ show: `sum ${named('收入', 'Revenue')}`, to },
        },
        { op: 'chart', type: 'column', data: to, title: t('各区域收入', 'Revenue by region') },
      ],
    });
  }
  const sheet = named('销售汇总', 'Sales Summary');
  const own = /\s/.test(sheet) ? `'${sheet}'` : sheet;
  if (question)
    return JSON.stringify({
      think: t(
        '你问的是哪个区域最好，合计行里就有答案，不用改表。',
        'You ask which region does best. The total row says it, and nothing has to change.',
      ),
      say:
        t(
          `华东的季度合计最高：468（${own}!B5），高于华南的 346 和华北的 280。三个区域每个月都在增长。`,
          `East has the highest total: 468 (${own}!B5), ahead of South with 346 and North with 280. All three grew every month.`,
        ) + fixed(),
      changes: [],
    });
  const total = t('合计', 'All regions');
  return JSON.stringify({
    think: t(
      '每个月只有分区域的数字，看不出总量。加一列合计，再用柱形图把三个月放在一起比较。',
      'Each month only has figures by region, and no total. A column adds them up, and a chart compares the three months.',
    ),
    say:
      t(
        '我加了一列各月合计，用的是公式，数字改了会跟着变；旁边画了一张柱形图。',
        'I added a column with the total of each month, as a formula that follows the figures, and a column chart beside the table.',
      ) + fixed(),
    changes: [
      { op: 'column', table: sheet, name: total, formula: '=SUM(B2:D2)' },
      {
        ...{ op: 'chart', type: 'column', data: sheet, labels: named('月份', 'Month') },
        ...{ values: [total], title: t('各月合计', 'Total by month') },
      },
    ],
  });
}
