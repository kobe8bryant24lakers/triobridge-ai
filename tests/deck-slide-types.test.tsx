import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { renderDeck } from '../src/presentation/render';
import type { DeckSlide } from '../src/presentation/types';
import { setUiLanguage } from '../src/i18n';

// Spy on exports and skip the browser download.
vi.mock('../src/presentation/render', async (original) => {
  const actual = await original<typeof import('../src/presentation/render')>();
  return { ...actual, renderDeck: vi.fn(actual.renderDeck), downloadPresentation: vi.fn() };
});

const slides = [
  { title: '季度复盘', layout: 'cover', subtitle: '经营团队', notes: '开场', sources: [] },
  {
    title: '今天的内容',
    layout: 'agenda',
    bullets: ['市场机会', '执行计划'],
    notes: '',
    sources: [],
  },
  { title: '市场机会', layout: 'section', notes: '', sources: [] },
  { title: '客户最在意响应速度', layout: 'statement', notes: '', sources: [] },
  {
    title: '选自建方案',
    layout: 'comparison',
    columns: [
      { heading: '自建', bullets: ['可控'] },
      { heading: '采购', bullets: ['更快'] },
    ],
    recommended: 0,
    notes: '',
    sources: [],
  },
  { title: '执行计划', layout: 'section', notes: '', sources: [] },
  { title: '谢谢', layout: 'closing', subtitle: '问答', notes: '', sources: [] },
];

async function generate() {
  const runtime: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access: createDemoPresentation(vi.fn()),
    busy: false,
    demo: false,
    modelStamp: 'model',
    request: vi.fn().mockResolvedValue(JSON.stringify({ title: '复盘', slides })),
    notify: vi.fn(),
    run: async (_label, work) => work(new AbortController().signal),
  };
  render(<DeckGenerator {...runtime} />);
  fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '季度复盘' } });
  fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: String(slides.length) } });
  await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
  const preview = within(await screen.findByRole('region', { name: '整稿预览' }));
  const show = (slide: number) =>
    userEvent.selectOptions(preview.getByLabelText('预览页面'), String(slide - 1));
  const editor = () =>
    within(preview.getByText('编辑本页文字与备注').closest('details') as HTMLElement);
  return { preview, show, editor };
}

beforeEach(() => setUiLanguage('zh-CN'));

describe('the new slide types in the deck editor', () => {
  it('numbers section slides in the preview', async () => {
    const { preview, show } = await generate();
    await show(6);
    expect(preview.getByRole('figure', { name: '第 6 页预览' }).textContent).toContain('02');
    await show(3);
    expect(preview.getByRole('figure', { name: '第 3 页预览' }).textContent).toContain('01');
  });

  it('offers a subtitle on statement slides, even when the model gave none', async () => {
    const { preview, show, editor } = await generate();
    await show(4);
    fireEvent.change(editor().getByLabelText('副标题'), { target: { value: '——客户访谈' } });
    expect(preview.getByRole('figure', { name: '第 4 页预览' }).textContent).toContain(
      '——客户访谈',
    );
  });

  it('labels agenda items as such', async () => {
    const { show, editor } = await generate();
    await show(2);
    expect(editor().getByLabelText('目录项（每行一条）')).toHaveValue('市场机会\n执行计划');
  });

  it('lets the recommended option be chosen or cleared', async () => {
    const { preview, show, editor } = await generate();
    await show(5);
    const choice = editor().getByLabelText('推荐方案');
    expect(
      within(choice)
        .getAllByRole('option')
        .map((o) => o.textContent),
    ).toEqual(['无', '方案 1', '方案 2']);
    expect(choice).toHaveValue('0');
    await userEvent.selectOptions(choice, '');
    expect(preview.getByRole('figure', { name: '第 5 页预览' }).textContent).not.toContain('推荐');
    await userEvent.click(preview.getByRole('button', { name: '下载完整 PPT' }));
    await vi.waitFor(() => expect(vi.mocked(renderDeck)).toHaveBeenCalled());
    const exported = vi.mocked(renderDeck).mock.lastCall![0].slides[4] as DeckSlide;
    expect('recommended' in exported).toBe(false);
  });
});
