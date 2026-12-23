import { render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { PptCard, type PptCardProps } from '../src/components/assistant/powerpoint/PptCard';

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
    renderCard({ generating: '规划页面… · 演示模型' });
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
