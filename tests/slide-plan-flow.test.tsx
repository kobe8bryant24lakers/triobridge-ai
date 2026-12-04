import { describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import type { ChatMessage } from '../src/core/types';
import { createDemoPresentation } from '../src/office/presentation-demo';

const layoutsOf = (count: number) =>
  Array.from({ length: count }, (_, i) =>
    i === 0 ? 'cover' : i === count - 1 ? 'closing' : 'bullets',
  );
const planJson = (titles = ['开场结论', '依据结论', '行动结论']) =>
  JSON.stringify({
    title: '季度复盘',
    slides: titles.map((title, i) => ({
      title,
      layout: layoutsOf(titles.length)[i],
      points: ['要点'],
      sources: [],
    })),
  });
const deckJson = (layouts = layoutsOf(3)) =>
  JSON.stringify({
    title: '模型标题',
    slides: layouts.map((layout, i) => ({
      title: `模型第 ${i + 1} 页`,
      layout,
      ...(layout === 'bullets' ? { bullets: ['内容'] } : { subtitle: '副标题' }),
      notes: '备注',
      sources: [],
    })),
  });

function setup(responses: string[]) {
  const request = vi.fn<PresentationRuntime['request']>();
  responses.forEach((response) => request.mockResolvedValueOnce(response));
  const notify = vi.fn();
  const runtime: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access: createDemoPresentation(vi.fn()),
    busy: false,
    demo: false,
    modelStamp: 'model',
    request,
    notify,
    run: async (_label, work) => {
      try {
        await work(new AbortController().signal);
      } catch (error) {
        notify((error as Error).message);
      }
    },
  };
  render(<DeckGenerator {...runtime} />);
  fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '季度复盘' } });
  fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: '3' } });
  return { request, notify };
}
const previewTitles = () =>
  within(screen.getByRole('combobox', { name: '预览页面' }))
    .getAllByRole('option')
    .map((option) => option.textContent);
const userMessage = (messages: ChatMessage[]) =>
  String(messages.find((message) => message.role === 'user')!.content);

describe('planning slides before building the deck', () => {
  it('plans, edits and builds exactly from the plan', async () => {
    const { request } = setup([planJson(), deckJson()]);
    await userEvent.click(screen.getByRole('button', { name: '规划页面' }));
    await waitFor(() => expect(screen.getByRole('heading', { name: '页面规划' })).toHaveFocus());
    fireEvent.change(screen.getByLabelText('第 2 页结论'), { target: { value: '我的结论' } });
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    expect(userMessage(request.mock.calls[1][0])).toContain('"plan"');
    expect(request.mock.calls[1][3]).toBe('presentation-deck');
    expect(previewTitles()).toEqual(['1. 开场结论', '2. 我的结论', '3. 行动结论']);
  });

  it("builds with the plan's slide count after the count field changes", async () => {
    setup([planJson(), deckJson()]);
    await userEvent.click(screen.getByRole('button', { name: '规划页面' }));
    fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: '5' } });
    expect(screen.getByText(/规划后素材或要求有变化/)).toBeInTheDocument();
    const build = screen.getByRole('button', { name: '按规划生成整套 PPT' });
    expect(build).toBeEnabled();
    await userEvent.click(build);
    expect(previewTitles()).toHaveLength(3);
  });

  it('keeps the plan and the earlier deck when a build breaks the plan', async () => {
    const { notify } = setup([planJson(), deckJson(), deckJson(['cover', 'closing', 'closing'])]);
    await userEvent.click(screen.getByRole('button', { name: '规划页面' }));
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    expect(notify).toHaveBeenLastCalledWith(expect.stringContaining('第 2 页'));
    expect(previewTitles()).toEqual(['1. 开场结论', '2. 依据结论', '3. 行动结论']);
    expect(screen.getByLabelText('第 2 页结论')).toHaveValue('依据结论');
  });

  it('plans again and restores the previous plan', async () => {
    setup([planJson(['一', '二', '三']), planJson(['甲', '乙', '丙'])]);
    await userEvent.click(screen.getByRole('button', { name: '规划页面' }));
    await userEvent.click(screen.getByRole('button', { name: '重新规划' }));
    expect(screen.getByLabelText('第 1 页结论')).toHaveValue('甲');
    await userEvent.click(screen.getByRole('button', { name: '恢复上一版规划' }));
    expect(screen.getByLabelText('第 1 页结论')).toHaveValue('一');
  });

  it('leaves one-step generation unchanged', async () => {
    const { request } = setup([deckJson()]);
    await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
    expect(request).toHaveBeenCalledTimes(1);
    expect(previewTitles()).toHaveLength(3);
    expect(screen.queryByRole('heading', { name: '页面规划' })).not.toBeInTheDocument();
  });

  it('keeps the plan in a collapsed section after building', async () => {
    setup([planJson(), deckJson()]);
    await userEvent.click(screen.getByRole('button', { name: '规划页面' }));
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    const summary = screen.getByText('页面规划（3 页）');
    expect(summary.tagName).toBe('SUMMARY');
    expect(summary.closest('details')).not.toHaveAttribute('open');
  });
});
