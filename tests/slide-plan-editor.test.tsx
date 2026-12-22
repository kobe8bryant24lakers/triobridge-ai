import { afterEach, describe, expect, it, vi } from 'vitest';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { useState } from 'react';
import { InsertBar } from '../src/components/presentation/InsertBar';
import { planBar, planNote, revealPlanSlide, SlidePlan } from '../src/components/SlidePlan';
import { setUiLanguage } from '../src/i18n';
import type { DeckPlan, PlanSlide } from '../src/presentation/plan';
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
  const sources = options.context ?? context;
  function Harness() {
    const [current, setCurrent] = useState(initial);
    const [open, setOpen] = useState<number>();
    return (
      <SlidePlan
        plan={current}
        context={sources}
        busy={false}
        outdated={options.outdated ?? false}
        canRestore={options.canRestore ?? false}
        open={open}
        onOpen={setOpen}
        onChange={(next) => {
          changes.push(next);
          setCurrent(next);
        }}
        onRestore={onRestore}
      >
        <InsertBar
          {...planBar({
            plan: current,
            context: sources,
            busy: false,
            onBuild,
            onReplan: vi.fn(),
            onFix: (problem) => revealPlanSlide(problem, setOpen),
          })}
        />
      </SlidePlan>
    );
  }
  render(<Harness />);
  return { changes, onBuild, onRestore, last: () => changes[changes.length - 1] };
}
const row = (n: number) => screen.getByRole('button', { name: new RegExp(`^第 ${n} 页 `) });
const openRow = (n: number) => userEvent.click(row(n));

describe('slide plan editor', () => {
  it('shows each slide as one closed row with its takeaway and layout', () => {
    renderPlan(plan(['开场', '业务痛点', '收尾']));
    const list = screen.getAllByRole('list')[0];
    expect(list).toHaveClass('slide-plan-rows');
    const rows = within(list).getAllByRole('listitem');
    expect(rows).toHaveLength(3);
    expect(
      within(list)
        .getAllByRole('heading')
        .map((heading) => heading.textContent),
    ).toEqual(['1第 1 页 开场 封面', '2第 2 页 业务痛点 要点', '3第 3 页 收尾 结束页']);
    for (const n of [1, 2, 3]) expect(row(n)).toHaveAttribute('aria-expanded', 'false');
    expect(within(list).queryAllByRole('textbox')).toEqual([]);
  });

  it('opens one row at a time, to its takeaway, layout and points', async () => {
    renderPlan(plan(['开场', '业务痛点', '收尾']));
    await openRow(2);
    expect(row(2)).toHaveAttribute('aria-expanded', 'true');
    const takeaway = screen.getByLabelText('第 2 页结论');
    const layout = screen.getByLabelText('第 2 页版式');
    const points = screen.getByLabelText('第 2 页要点（每行一条）');
    expect(takeaway).toHaveValue('业务痛点');
    expect(
      takeaway.compareDocumentPosition(layout) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
    expect(layout.compareDocumentPosition(points) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    await openRow(3);
    expect(row(2)).toHaveAttribute('aria-expanded', 'false');
    expect(screen.queryByLabelText('第 2 页结论')).not.toBeInTheDocument();
    expect(screen.getByLabelText('第 3 页结论')).toHaveValue('收尾');
    await openRow(3);
    expect(screen.queryByLabelText('第 3 页结论')).not.toBeInTheDocument();
  });

  it('edits takeaways, points and the presentation title', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    await openRow(2);
    const takeaway = screen.getByLabelText('第 2 页结论');
    await user.clear(takeaway);
    await user.type(takeaway, '营收逐月上升');
    expect(last().slides[1].title).toBe('营收逐月上升');
    expect(row(2)).toHaveTextContent('营收逐月上升');
    await user.type(screen.getByLabelText('第 2 页要点（每行一条）'), '七月{Enter}{Enter}');
    expect(last().slides[1].points).toEqual(['七月', '', '']);
    expect(row(2)).toHaveTextContent('要点 · 1 条');
    await user.click(screen.getByRole('button', { name: '修改演示稿标题' }));
    await user.type(screen.getByLabelText('演示稿标题'), '{End}（终版）{Enter}');
    expect(last().title).toBe('季度复盘（终版）');
    expect(screen.getByText('季度复盘（终版）')).toBeInTheDocument();
  });

  const layoutOptions = () =>
    within(screen.getByLabelText('第 2 页版式'))
      .getAllByRole('option')
      .map((o) => o.textContent);

  it('offers no chart layout without a chartable table', async () => {
    renderPlan(plan(['开场', '依据', '行动']), { context: empty });
    await openRow(2);
    expect(layoutOptions()).not.toContain('数据图表');
  });

  it('binds a chart to a supported table and clears it for text layouts', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    await openRow(2);
    expect(layoutOptions()).toContain('数据图表');
    await user.selectOptions(screen.getByLabelText('第 2 页版式'), 'chart');
    expect(screen.getByLabelText('第 2 页数据')).toHaveValue('t1');
    expect(last().slides[1].tableId).toBe('t1');
    expect(row(2)).toHaveTextContent('数据图表 · 经营数据.xlsx · 收入');
    await user.selectOptions(screen.getByLabelText('第 2 页版式'), 'bullets');
    expect(screen.queryByLabelText('第 2 页数据')).not.toBeInTheDocument();
    expect(last().slides[1].tableId).toBeUndefined();
  });

  it('moves the open slide and keeps the focus on it', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    await openRow(2);
    await user.click(screen.getByRole('button', { name: '第 2 页下移' }));
    expect(last().slides.map((s) => s.title)).toEqual(['开场', '行动', '依据']);
    expect(screen.getByLabelText('第 3 页结论')).toHaveValue('依据');
    // At the end it can't go further down, so its other move button takes the focus.
    await waitFor(() => expect(screen.getByRole('button', { name: '第 3 页上移' })).toHaveFocus());
  });

  it('opens a new slide with the caret in its takeaway', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '行动']));
    await openRow(1);
    await user.click(screen.getByRole('button', { name: '在第 1 页后添加一页' }));
    expect(last().slides).toHaveLength(4);
    expect(last().slides[1]).toMatchObject({ title: '', layout: 'bullets', points: [] });
    await waitFor(() => expect(screen.getByLabelText('第 2 页结论')).toHaveFocus());
    expect(row(1)).toHaveAttribute('aria-expanded', 'false');
  });

  it('removes a slide and moves the focus to the row in its place', async () => {
    const user = userEvent.setup();
    const { last } = renderPlan(plan(['开场', '依据', '风险', '行动']));
    await openRow(4);
    await user.click(screen.getByRole('button', { name: '删除第 4 页' }));
    await waitFor(() => expect(row(3)).toHaveFocus());
    await openRow(2);
    await user.click(screen.getByRole('button', { name: '删除第 2 页' }));
    expect(last().slides.map((s) => s.title)).toEqual(['开场', '风险']);
    await waitFor(() => expect(row(2)).toHaveFocus());
    expect(row(2)).toHaveAttribute('aria-expanded', 'false');
    // Two slides are the fewest a plan can have.
    await openRow(1);
    expect(screen.getByRole('button', { name: '删除第 1 页' })).toBeDisabled();
  });

  it('stops adding at 20 slides', async () => {
    renderPlan(plan(Array.from({ length: 20 }, (_, i) => `第 ${i + 1} 个结论`)));
    await openRow(1);
    expect(screen.getByRole('button', { name: '在第 1 页后添加一页' })).toBeDisabled();
  });

  it('says on its row why a slide stops the build, and opens it from the footer', async () => {
    const long = Array.from({ length: 5 }, (_, i) => `要点 ${i + 1}`);
    const blocked = plan(['开场', '', '依据', '行动']);
    blocked.slides[2].points = long;
    const { onBuild, last } = renderPlan(blocked);
    expect(row(2)).toHaveTextContent('第 2 页还没有结论标题。');
    expect(row(3)).toHaveTextContent('第 3 页最多 4 条要点。');
    const build = screen.getByRole('button', { name: '按规划生成 4 页' });
    expect(build).toBeDisabled();
    expect(build).toHaveAccessibleDescription('第 2 页还没有结论标题。');
    await userEvent.click(screen.getByRole('button', { name: '第 2 页还没有结论标题。' }));
    const takeaway = await screen.findByLabelText('第 2 页结论');
    await waitFor(() => expect(takeaway).toHaveFocus());
    await userEvent.type(takeaway, '痛点');
    // The next reason takes its place, and leads to the field it is about.
    await userEvent.click(screen.getByRole('button', { name: '第 3 页最多 4 条要点。' }));
    const points = await screen.findByLabelText('第 3 页要点（每行一条）');
    await waitFor(() => expect(points).toHaveFocus());
    await userEvent.clear(points);
    expect(last().slides[2].points).toEqual(['']);
    expect(build).toBeEnabled();
    expect(build).not.toHaveAttribute('aria-describedby');
    await userEvent.click(build);
    expect(onBuild).toHaveBeenCalledTimes(1);
  });

  it('says when the presentation has no title', () => {
    renderPlan({ ...plan(['开场', '行动']), title: ' ' });
    expect(screen.getByRole('button', { name: '按规划生成 2 页' })).toHaveAccessibleDescription(
      '请填写不超过 100 字符的演示稿标题。',
    );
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

describe("a row's note", () => {
  const slide = (patch: Partial<PlanSlide>): PlanSlide => ({
    title: '结论',
    layout: 'bullets',
    points: ['甲', ' ', '乙'],
    sources: [],
    ...patch,
  });
  afterEach(() => setUiLanguage('zh-CN'));

  it('counts points, metrics and steps, and names a cover or its data', () => {
    expect(planNote(slide({}), context)).toBe('要点 · 2 条');
    expect(planNote(slide({ points: [] }), context)).toBe('要点');
    expect(planNote(slide({ layout: 'metrics' }), context)).toBe('关键指标 · 2 项');
    expect(planNote(slide({ layout: 'process' }), context)).toBe('流程 · 2 步');
    expect(planNote(slide({ layout: 'cover' }), context)).toBe('封面');
    expect(planNote(slide({ layout: 'table', tableId: 't1' }), context)).toBe(
      '数据表格 · 经营数据.xlsx · 收入',
    );
  });

  it('reads naturally in English', () => {
    setUiLanguage('en');
    expect(planNote(slide({ points: ['a'] }), context)).toBe('Bullets · 1 point');
    expect(planNote(slide({}), context)).toBe('Bullets · 2 points');
    expect(planNote(slide({ layout: 'process' }), context)).toBe('Process · 2 steps');
    expect(planNote(slide({ layout: 'metrics' }), context)).toBe('Key metrics · 2 metrics');
  });
});
