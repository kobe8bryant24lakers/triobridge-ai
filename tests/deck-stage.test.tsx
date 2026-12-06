import { describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { createDemoPresentation } from '../src/office/presentation-demo';

const slides = [
  { title: '开场', layout: 'bullets', bullets: ['目标'], notes: '', sources: [] },
  { title: '业务痛点', layout: 'bullets', bullets: ['等待太久'], notes: '讲稿', sources: [] },
  { title: '下一步', layout: 'bullets', bullets: ['试点'], notes: '讲稿', sources: [] },
];
async function generate() {
  const runtime: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access: createDemoPresentation(vi.fn()),
    busy: false,
    demo: false,
    modelStamp: 'model',
    request: vi.fn().mockResolvedValueOnce(JSON.stringify({ title: '复盘', slides })),
    notify: vi.fn(),
    run: async (_label, work) => work(new AbortController().signal),
  };
  render(<DeckGenerator {...runtime} />);
  fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '复盘' } });
  fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: '3' } });
  await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
  await screen.findByRole('region', { name: '整稿预览' });
}
const inspector = () =>
  within(
    screen
      .getByRole('heading', { name: /^修改第 \d+ 页$/ })
      .closest('.ppt-inspector') as HTMLElement,
  );

describe('the deck stage and slide inspector', () => {
  it("shows this slide's findings in the inspector", async () => {
    await generate();
    expect(inspector().getByRole('heading', { name: '检查结果' })).toBeInTheDocument();
    expect(inspector().getByText('补充演讲备注')).toBeInTheDocument();
  });

  it('moves through slides with the arrow keys', async () => {
    await generate();
    const list = screen.getByRole('list', { name: '幻灯片缩略图' });
    within(list).getByRole('button', { name: '第 1 页：开场' }).focus();
    await userEvent.keyboard('{ArrowRight}');
    expect(screen.getByRole('figure', { name: '第 2 页预览' })).toBeInTheDocument();
    expect(within(list).getByRole('button', { name: '第 2 页：业务痛点' })).toHaveFocus();
  });

  it('shows the slide fields without another disclosure', async () => {
    await generate();
    expect(inspector().getByLabelText('页面标题')).toHaveValue('开场');
    expect(inspector().getByLabelText('演讲备注')).toBeInTheDocument();
    expect(screen.queryByText('编辑本页文字与备注')).not.toBeInTheDocument();
  });

  it("names the slide's layout", async () => {
    await generate();
    expect(inspector().getByText(/^版式：/)).toBeInTheDocument();
  });
});
