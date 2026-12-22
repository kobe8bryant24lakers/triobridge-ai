import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { PptCard, type PptCardProps } from '../src/components/assistant/powerpoint/PptCard';
import { ReportPlan } from '../src/components/ReportPlan';
import type { ReportPlan as Outline } from '../src/core/report-plan';

function renderCard(parts: Partial<PptCardProps> = {}) {
  const onDiscard = vi.fn();
  render(
    <PptCard
      panelRef={null}
      title="演示稿"
      onDismissNotice={vi.fn()}
      onDiscard={onDiscard}
      discardDisabled={false}
      {...parts}
    />,
  );
  return { onDiscard };
}

describe("a PowerPoint card's footer", () => {
  it('puts the main action, its other ways and 放弃 in one group', async () => {
    const insert = vi.fn();
    const download = vi.fn();
    const { onDiscard } = renderCard({
      bar: {
        label: '使用这份草稿',
        note: '新页面添加在当前演示稿末尾。',
        primary: { label: '插入当前演示稿末尾', onClick: insert, disabled: false },
        alternatives: [{ kind: 'item', id: 'download', label: '下载完整 PPT', onSelect: download }],
        menuLabel: '更多使用方式',
      },
    });
    const footer = within(screen.getByRole('group', { name: '使用这份草稿' }));
    expect(
      footer.getAllByRole('button').map((button) => button.title || button.textContent),
    ).toEqual(['插入当前演示稿末尾', '更多使用方式', '放弃']);
    expect(footer.getByText('新页面添加在当前演示稿末尾。')).toBeInTheDocument();
    await userEvent.click(footer.getByRole('button', { name: '插入当前演示稿末尾' }));
    expect(insert).toHaveBeenCalledTimes(1);
    await userEvent.click(footer.getByRole('button', { name: '更多使用方式' }));
    await userEvent.click(screen.getByRole('menuitem', { name: '下载完整 PPT' }));
    expect(download).toHaveBeenCalledTimes(1);
    await userEvent.click(footer.getByRole('button', { name: '放弃' }));
    expect(onDiscard).toHaveBeenCalledTimes(1);
  });

  it('offers 放弃 alone while there is nothing to use', () => {
    renderCard();
    const card = within(screen.getByRole('region', { name: '演示稿' }));
    expect(card.getAllByRole('button').map((button) => button.textContent)).toEqual(['放弃']);
  });

  it('shows a second action, and says why the main one is blocked', async () => {
    const replan = vi.fn();
    renderCard({
      bar: {
        label: '使用这份规划',
        primary: {
          label: '按规划生成 3 页',
          onClick: vi.fn(),
          disabled: true,
          describedBy: 'plan-problem',
        },
        secondary: { label: '重新规划', onClick: replan, disabled: false },
        children: <p id="plan-problem">第 2 页还没有结论标题。</p>,
      },
    });
    const footer = within(screen.getByRole('group', { name: '使用这份规划' }));
    expect(footer.getByRole('button', { name: '按规划生成 3 页' })).toHaveAccessibleDescription(
      '第 2 页还没有结论标题。',
    );
    // What blocks it comes before the buttons.
    const reason = footer.getByText('第 2 页还没有结论标题。');
    const again = footer.getByRole('button', { name: '重新规划' });
    expect(reason.compareDocumentPosition(again) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    await userEvent.click(again);
    expect(replan).toHaveBeenCalledTimes(1);
  });
});

describe("a report outline's footer", () => {
  const sound: Outline = {
    title: '三季度经营报告',
    sections: [
      { heading: '收入回顾', points: ['九月收入'], sources: [] },
      { heading: '成本', points: ['人工'], sources: [] },
    ],
  };
  const renderOutline = (plan: Outline, onCard = true) =>
    render(
      <ReportPlan
        plan={plan}
        context={{ includeImages: false, materials: [] }}
        busy={false}
        outdated={false}
        canRestore={false}
        onChange={vi.fn()}
        onBuild={vi.fn()}
        onReplan={vi.fn()}
        onRestore={vi.fn()}
        footer={onCard ? { onDiscard: vi.fn(), discardDisabled: false } : undefined}
      />,
    );
  const [first, second] = sound.sections;

  it.each<[string, Outline, string, string]>([
    ['its title', { ...sound, title: ' ' }, '请填写不超过 120 字符的报告标题。', '报告标题'],
    [
      'a heading',
      { ...sound, sections: [first, { ...second, heading: '' }, { ...second, heading: '' }] },
      '第 2 节还没有标题。',
      '第 2 节标题',
    ],
    [
      'the points',
      { ...sound, sections: [first, { ...second, points: [] }] },
      '第 2 节至少需要一条要点。',
      '第 2 节要点（每行一条）',
    ],
  ])('names the first thing missing, %s, and goes to it', async (_, plan, text, field) => {
    renderOutline(plan);
    const footer = within(screen.getByRole('group', { name: '报告提纲' }));
    const build = footer.getByRole('button', { name: '按提纲生成报告' });
    expect(build).toBeDisabled();
    expect(build).toHaveAccessibleDescription(text);
    // One line over the buttons, however much is missing.
    expect(footer.getAllByText(/^(第 \d+ 节|请填写)/)).toHaveLength(1);
    await userEvent.click(footer.getByRole('button', { name: text }));
    await waitFor(() => expect(screen.getByRole('textbox', { name: field })).toHaveFocus());
  });

  it('goes to a table that is gone', async () => {
    renderOutline({ ...sound, sections: [first, { ...second, tableId: 'm1-t1' }] });
    await userEvent.click(screen.getByRole('button', { name: /^第 2 节的表格已不可用/ }));
    await waitFor(() =>
      expect(screen.getByRole('combobox', { name: '第 2 节表格' })).toHaveFocus(),
    );
  });

  it('lists everything missing where the outline is folded under its report', () => {
    renderOutline({ title: '', sections: [{ ...first, heading: '' }, second] }, false);
    expect(screen.getAllByRole('listitem').map((item) => item.textContent)).toEqual(
      expect.arrayContaining(['请填写不超过 120 字符的报告标题。', '第 1 节还没有标题。']),
    );
  });
});
