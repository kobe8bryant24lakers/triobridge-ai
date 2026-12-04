import { describe, expect, it, vi } from 'vitest';
import { render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { ReportPreview } from '../src/components/StructuredPreview';
import { ReportEditor } from '../src/components/ReportEditor';
import { parseReport } from '../src/core/structured-output';

describe('report list preview', () => {
  it.each([
    [['1. 补齐 12 份资料。', '2. 保留 <待补充>&复核'], 'P'],
    [['补齐资料', '复核'], 'LI'],
    [['1. 补齐资料', '未编号的复核'], 'LI'],
  ])('matches Word list presentation and keeps authored wording', (bullets, tag) => {
    const report = parseReport(
      JSON.stringify({
        title: '验收报告',
        sections: [{ heading: '后续行动', bullets }],
      }),
    );
    render(<ReportPreview report={report} />);
    const items = screen.getAllByRole('listitem');
    expect(items.map((item) => item.tagName)).toEqual(bullets.map(() => tag));
    expect(items.map((item) => item.textContent)).toEqual(bullets);
    expect(screen.getAllByRole('list')).toHaveLength(1);
  });
});

describe('report sources in the preview and editor', () => {
  const report = parseReport(
    JSON.stringify({
      title: '季度经营报告',
      sections: [
        {
          heading: '收入',
          paragraphs: ['九月收入 1840 万。'],
          sources: ['季度数据.xlsx', '会议纪要.docx'],
        },
        { heading: '风险', bullets: ['待补充'] },
      ],
    }),
  );

  it('shows source lines and references', () => {
    render(<ReportPreview report={report} />);
    expect(screen.getByText('来源：季度数据.xlsx、会议纪要.docx')).toBeInTheDocument();
    const references = screen.getByRole('heading', { name: '参考资料' }).closest('section')!;
    expect(
      within(references)
        .getAllByRole('listitem')
        .map((item) => item.textContent),
    ).toEqual(['季度数据.xlsx', '会议纪要.docx']);
  });

  it('removes a source in the editor', async () => {
    const onChange = vi.fn();
    render(<ReportEditor report={report} disabled={false} onChange={onChange} />);
    await userEvent.click(screen.getByRole('button', { name: '移除来源 会议纪要.docx' }));
    expect(onChange.mock.calls[0][0].sections[0].sources).toEqual(['季度数据.xlsx']);
  });
});
