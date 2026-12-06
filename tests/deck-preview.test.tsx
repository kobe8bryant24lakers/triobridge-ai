import { afterEach, describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { setUiLanguage } from '../src/i18n';

const titles = ['开场', '业务痛点', '工具成效'];
async function startDraft() {
  const slides = titles.map((title, i) => ({
    title,
    layout: 'bullets',
    bullets: ['保留这个例子', '核对第二项'],
    notes: '讲稿' + i,
    sources: [],
  }));
  const runtime: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access: createDemoPresentation(vi.fn()),
    busy: false,
    demo: false,
    modelStamp: 'model',
    request: vi.fn().mockResolvedValueOnce(JSON.stringify({ title: '经验分享', slides })),
    notify: vi.fn(),
    run: async (_label, work) => work(new AbortController().signal),
  };
  render(<DeckGenerator {...runtime} />);
  fireEvent.change(screen.getByRole('textbox', { name: /演示要求|Presentation brief/ }), {
    target: { value: '分享开发经验' },
  });
  fireEvent.change(screen.getByLabelText(/生成页数|Number of slides/), {
    target: { value: '3' },
  });
  await userEvent.click(screen.getByRole('button', { name: /生成整套 PPT|Generate deck/ }));
  return within(await screen.findByRole('region', { name: /整稿预览|Deck preview/ }));
}
const thumbnails = (preview: ReturnType<typeof within>) =>
  preview.getAllByRole('button').filter((b: HTMLElement) => b.closest('.deck-thumbnails'));

afterEach(() => setUiLanguage('zh-CN'));

describe('drawn deck preview', () => {
  it('shows every slide as a thumbnail and selects one', async () => {
    const preview = await startDraft();
    const list = preview.getByRole('list', { name: '幻灯片缩略图' });
    const buttons = within(list).getAllByRole('button');
    expect(buttons.map((b) => b.getAttribute('aria-label'))).toEqual([
      '第 1 页：开场',
      '第 2 页：业务痛点',
      '第 3 页：工具成效',
    ]);
    await userEvent.click(buttons[2]);
    expect(preview.getByRole('combobox', { name: '预览页面' })).toHaveValue('2');
    expect(buttons[2]).toHaveAttribute('aria-current', 'true');
  });

  it('draws the current slide with an honest caption', async () => {
    const preview = await startDraft();
    expect(preview.getByRole('figure', { name: '第 1 页预览' })).toHaveTextContent('开场');
    expect(preview.getByText(/预览按导出版式绘制/)).toBeInTheDocument();
    expect(preview.queryByText(/内容与版式概览/)).not.toBeInTheDocument();
  });

  it('ends the preview with delivery, after the slide inspector', async () => {
    const preview = await startDraft();
    const delivery = preview.getByRole('heading', { name: '使用这份草稿' });
    const slideTools = preview.getByRole('heading', { name: '修改第 1 页' });
    expect(
      slideTools.compareDocumentPosition(delivery) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
    expect(preview.queryByRole('button', { name: '下载与使用' })).not.toBeInTheDocument();
  });

  it('follows edits and reordering', async () => {
    const preview = await startDraft();
    fireEvent.change(preview.getByRole('combobox', { name: '预览页面' }), {
      target: { value: '1' },
    });
    fireEvent.change(preview.getByLabelText('页面标题'), { target: { value: '新标题' } });
    expect(thumbnails(preview)[1]).toHaveAttribute('aria-label', '第 2 页：新标题');
    await userEvent.click(preview.getByRole('button', { name: '页面前移' }));
    expect(thumbnails(preview).map((b: HTMLElement) => b.getAttribute('aria-label'))).toEqual([
      '第 1 页：新标题',
      '第 2 页：开场',
      '第 3 页：工具成效',
    ]);
  });

  it('labels thumbnails in English', async () => {
    setUiLanguage('en');
    const preview = await startDraft();
    expect(thumbnails(preview)[0]).toHaveAttribute('aria-label', 'Slide 1: 开场');
    expect(preview.getByText(/Drawn from the export layout/)).toBeInTheDocument();
  });
});
