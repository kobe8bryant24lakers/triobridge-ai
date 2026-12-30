import { t } from '../i18n';
import { memoryDocument, type Given, type MemoryDocument } from '../document/memory';
import type { ReportContent } from '../core/types';
import { getComplexSamples, type DemoScenario } from './complex-samples';

/** A report as it stands in a document. */
export function reportAsText({ title, sections }: ReportContent): Given[] {
  return [
    { text: title, style: 'title' },
    ...sections.flatMap(({ heading, paragraphs, bullets, table }): Given[] => [
      `# ${heading}`,
      ...paragraphs,
      ...bullets.map((text) => `- ${text}`),
      ...(table ? [[table.headers, ...table.rows]] : []),
    ]),
  ];
}

/** The document of the browser demo, with a few things in it to put right. */
export function createDemoDocument(scenario: DemoScenario): MemoryDocument {
  const name = t('示例文档.docx', 'Sample document.docx');
  if (scenario === 'complex') {
    const doc = memoryDocument(reportAsText(getComplexSamples().report), { name });
    return at(doc, 3);
  }
  const doc = memoryDocument(
    [
      { text: t('季度工作回顾', 'Quarterly review'), style: 'title' },
      `# ${t('进展', 'Progress')}`,
      t(
        '本季度，我们的团队在三个方面取得了进展。首先，客户反馈的平均响应时间从 24 小时缩短至 8 小时。其次，新版入门指南已上线，帮助新用户更快完成配置。最后，我们计划在下季度进一步优化跨团队协作流程，让信息传递更加顺畅。',
        'This quarter, our team made progress in three areas. Average response time for customer feedback fell from 24 hours to 8 hours. The new onboarding guide helps users finish setup faster. Next quarter, we plan to improve cross-team handovers.',
      ),
      `# ${t('待解决', 'Open points')}`,
      `- ${t('入门指南的的英文版还没有完成。', 'The onboarding guide is is not available in French yet.')}`,
      `- ${t('两个客户还在用旧表单，一个客戶希望安排培训。', 'Two customers still use the old form, and one costumer asked for training.')}`,
      // Bold words that are meant as a heading.
      { text: t('下一步', 'Next steps'), look: { bold: true, size: 14 } },
      t('下面两件事已经确定负责人。', 'These two have an owner already.'),
      [
        [t('事项', 'Step'), t('负责人', 'Owner'), t('截止', 'Due')],
        [t('优化协作流程', 'Improve handovers'), t('运营组', 'Operations'), t('3 月', 'March')],
        [t('翻译指南', 'Translate the guide'), t('支持组', 'Support'), t('4 月', 'April')],
      ],
      t('有问题请联系项目办公室。', 'Questions go to the project office.'),
    ],
    { name },
  );
  return at(doc, 3);
}
/** The cursor is in a paragraph. */
function at(doc: MemoryDocument, paragraph: number): MemoryDocument {
  doc.selected = { from: { at: paragraph, offset: 0 }, to: { at: paragraph, offset: 0 } };
  return doc;
}
