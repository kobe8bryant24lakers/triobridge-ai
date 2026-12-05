import { describe, expect, it, vi } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { useState } from 'react';
import { SlidePlan } from '../src/components/SlidePlan';
import type { DeckPlan } from '../src/presentation/plan';
import type { MaterialContext } from '../src/presentation/types';

const context: MaterialContext = {
  includeImages: false,
  materials: [
    {
      id: 'm1',
      name: '经营数据.xlsx',
      kind: 'spreadsheet',
      text: '',
      tables: [
        {
          id: 't1',
          name: '收入',
          headers: ['月份', '收入'],
          rows: [
            ['七月', 1280],
            ['八月', 1560],
          ],
        },
      ],
    },
  ],
};
const empty: MaterialContext = { includeImages: false, materials: [] };
const plan = (titles: string[]): DeckPlan => ({
  title: '季度复盘',
  slides: titles.map((title, i) => ({
    title,
    layout: i === 0 ? 'cover' : i === titles.length - 1 ? 'closing' : 'bullets',
    points: [],
    sources: [],
  })),
});

function renderPlan(
  initial: DeckPlan,
  options: { context?: MaterialContext; outdated?: boolean; canRestore?: boolean } = {},
) {
  const changes: DeckPlan[] = [];
  const onBuild = vi.fn();
  const onRestore = vi.fn();
  function Harness() {
    const [current, setCurrent] = useState(initial);
    return (
      <SlidePlan
        plan={current}
        context={options.context ?? context}
        busy={false}
        outdated={options.outdated ?? false}
        canRestore={options.canRestore ?? false}
        onChange={(next) => {
          changes.push(next);
          setCurrent(next);
        }}
        onBuild={onBuild}
        onReplan={vi.fn()}
        onRestore={onRestore}
      />
    );
  }
  render(<Harness />);
  return { changes, onBuild, onRestore, last: () => changes[changes.length - 1] };
}

describe('slide plan editor', () => {
  it('shows each planned slide as one row', () => {
    renderPlan(plan(['开场', '业务痛点', '收尾']));
    const list = screen.getAllByRole('list')[0];
    expect(list).toHaveClass('slide-plan-rows');
    const rows = within(list).getAllByRole('listitem');
    expect(rows).toHaveLength(3);
    rows.forEach((row, index) => {
      const n = index + 1;
      expect(row).toHaveClass('slide-plan-row');
      expect(within(row).getByRole('heading', { name: `第 ${n} 页` })).toBeInTheDocument();
      const takeaway = within(row).getByLabelText(`第 ${n} 页结论`);
      const layout = within(row).getByLabelText(`第 ${n} 页版式`);
      const points = within(row).getByLabelText(`第 ${n} 页要点（每行一条）`);
      expect(
        takeaway.compareDocumentPosition(layout) & Node.DOCUMENT_POSITION_FOLLOWING,
      ).toBeTruthy();
      expect(
        layout.compareDocumentPosition(points) & Node.DOCUMENT_POSITION_FOLLOWING,
      ).toBeTruthy();
      expect(points).toHaveAttribute('rows', '1');
    });
  });

  it('edits takeaways, points and the presentation title', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    const takeaway = screen.getByLabelText('第 2 页结论');
    await user.clear(takeaway);
    await user.type(takeaway, '营收逐月上升');
    expect(last().slides[1].title).toBe('营收逐月上升');
    await user.type(screen.getByLabelText('第 2 页要点（每行一条）'), '七月{Enter}{Enter}');
    expect(last().slides[1].points).toEqual(['七月', '', '']);
    await user.type(screen.getByLabelText('演示稿标题'), '（终版）');
    expect(last().title).toBe('季度复盘（终版）');
  });

  const layoutOptions = () =>
    within(screen.getByLabelText('第 2 页版式'))
      .getAllByRole('option')
      .map((o) => o.textContent);

  it('offers no chart layout without a chartable table', () => {
    renderPlan(plan(['开场', '依据', '行动']), { context: empty });
    expect(layoutOptions()).not.toContain('数据图表');
  });

  it('binds a chart to a supported table and clears it for text layouts', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    expect(layoutOptions()).toContain('数据图表');
    await user.selectOptions(screen.getByLabelText('第 2 页版式'), 'chart');
    expect(screen.getByLabelText('第 2 页数据')).toHaveValue('t1');
    expect(last().slides[1].tableId).toBe('t1');
    await user.selectOptions(screen.getByLabelText('第 2 页版式'), 'bullets');
    expect(screen.queryByLabelText('第 2 页数据')).not.toBeInTheDocument();
    expect(last().slides[1].tableId).toBeUndefined();
  });

  it('moves, removes and adds slides', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    await user.click(screen.getByRole('button', { name: '第 2 页下移' }));
    expect(last().slides.map((s) => s.title)).toEqual(['开场', '行动', '依据']);
    await waitFor(() => expect(screen.getByRole('button', { name: '第 3 页上移' })).toHaveFocus());
    await user.click(screen.getByRole('button', { name: '在第 1 页后添加一页' }));
    expect(last().slides).toHaveLength(4);
    expect(last().slides[1]).toMatchObject({ title: '', layout: 'bullets', points: [] });
    await user.click(screen.getByRole('button', { name: '删除第 2 页' }));
    await user.click(screen.getByRole('button', { name: '删除第 2 页' }));
    expect(last().slides).toHaveLength(2);
    expect(screen.getByRole('button', { name: '删除第 1 页' })).toBeDisabled();
  });

  it('stops adding at 20 slides', () => {
    renderPlan(plan(Array.from({ length: 20 }, (_, i) => `第 ${i + 1} 个结论`)));
    expect(screen.getByRole('button', { name: '在第 1 页后添加一页' })).toBeDisabled();
  });

  it('explains why building is blocked', () => {
    const { onBuild } = renderPlan(plan(['开场', '', '行动']));
    const build = screen.getByRole('button', { name: '按规划生成整套 PPT' });
    expect(build).toBeDisabled();
    expect(build).toHaveAccessibleDescription(expect.stringContaining('第 2 页'));
    expect(onBuild).not.toHaveBeenCalled();
  });

  it('labels a plan made from earlier inputs and can restore the previous plan', async () => {
    const { onRestore } = renderPlan(plan(['开场', '依据', '行动']), {
      outdated: true,
      canRestore: true,
    });
    expect(screen.getByText(/规划后素材或要求有变化/)).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '恢复上一版规划' }));
    expect(onRestore).toHaveBeenCalledTimes(1);
  });
});
