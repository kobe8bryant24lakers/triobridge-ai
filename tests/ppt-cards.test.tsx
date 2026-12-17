import { createRef } from 'react';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { act, render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DataChart } from '../src/components/DataChart';
import { DEFAULT_DESIGN, DeckGenerator, type DeckDesign } from '../src/components/DeckGenerator';
import { PresentationEdit } from '../src/components/PresentationEdit';
import type {
  CardHandle,
  CardStatus,
  PresentationRuntime,
} from '../src/components/presentation-runtime';
import type { ChatMessage } from '../src/core/types';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { planMessages } from '../src/presentation/plan';
import type { PresentationAccess, PresentationInsertTarget } from '../src/presentation/types';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn().mockResolvedValue('rendered-pptx'),
}));

const layoutsOf = (count: number) =>
  Array.from({ length: count }, (_, i) =>
    i === 0 ? 'cover' : i === count - 1 ? 'closing' : 'bullets',
  );
const planJson = (titles: string[]) =>
  JSON.stringify({
    title: '季度复盘',
    slides: titles.map((title, i) => ({
      title,
      layout: layoutsOf(titles.length)[i],
      points: ['要点'],
      sources: [],
    })),
  });
const titlesOf = (count: number) => Array.from({ length: count }, (_, i) => `第 ${i + 1} 页结论`);
const deckJson = (count: number, prefix = '模型第') =>
  JSON.stringify({
    title: '模型标题',
    slides: layoutsOf(count).map((layout, i) => ({
      title: `${prefix} ${i + 1} 页`,
      layout,
      ...(layout === 'bullets' ? { bullets: ['内容'] } : { subtitle: '副标题' }),
      notes: '备注',
      sources: [],
    })),
  });
const lastUserText = (messages: ChatMessage[]) =>
  String(messages.filter((message) => message.role === 'user').slice(-1)[0].content);

const target: PresentationInsertTarget = {
  slideIds: ['original-1', 'original-2'],
  size: { width: 960, height: 540 },
};

function hostAccess(): PresentationAccess {
  return {
    capabilities: {
      read: true,
      selected: true,
      reorder: true,
      insert: true,
      create: true,
      thumbnail: false,
      backup: false,
    },
    read: vi.fn(),
    prepareInsert: vi.fn().mockResolvedValue(target),
    insert: vi.fn().mockResolvedValue(undefined),
    apply: vi.fn(),
    create: vi.fn(),
    thumbnail: vi.fn(),
    backup: vi.fn(),
  };
}

function runtime(responses: string[], access: PresentationAccess = hostAccess()) {
  const request = vi.fn<PresentationRuntime['request']>();
  responses.forEach((response) => request.mockResolvedValueOnce(response));
  const notify = vi.fn();
  const errors = vi.fn();
  const props: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access,
    busy: false,
    demo: false,
    modelStamp: 'model',
    request,
    notify,
    run: async (_label, work) => {
      try {
        await work(new AbortController().signal);
      } catch (error) {
        errors(error);
      }
    },
  };
  return { props, request, notify, errors, access };
}

beforeEach(() => vi.clearAllMocks());

describe('the deck card', () => {
  it('starts a deck card with a plan from the entry', async () => {
    const { props, request } = runtime([planJson(titlesOf(10))]);
    render(
      <DeckGenerator {...props} variant="card" entry={{ brief: '季度经营汇报', count: 10 }} />,
    );
    await waitFor(() => expect(request).toHaveBeenCalledTimes(1));
    expect(request.mock.calls[0][0]).toEqual(planMessages(props.context, '季度经营汇报', 10));
    expect(await screen.findAllByLabelText(/^第 \d+ 页结论$/)).toHaveLength(10);
    // The card's header names the plan and counts its slides; the plan doesn't repeat them.
    expect(screen.queryByRole('heading', { name: '页面规划' })).toBeNull();
    expect(screen.queryByLabelText('演示要求')).toBeNull();
    expect(screen.queryByRole('button', { name: '生成整套 PPT' })).toBeNull();
  });

  it('builds from the plan with insert enabled and no outdated warning', async () => {
    const onStatus = vi.fn<(status: CardStatus) => void>();
    const { props } = runtime([planJson(titlesOf(3)), deckJson(3)]);
    render(
      <DeckGenerator
        {...props}
        variant="card"
        entry={{ brief: '季度复盘', count: 3 }}
        onStatus={onStatus}
      />,
    );
    await screen.findByRole('button', { name: '按规划生成整套 PPT' });
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    const insert = await screen.findByRole('button', { name: '插入当前演示稿末尾' });
    expect(insert).toBeEnabled();
    // The note describes the main button, which appends in a card.
    expect(screen.getByText('新页面添加在当前演示稿末尾。')).toBeInTheDocument();
    expect(screen.queryByText(/已变化/)).toBeNull();
    expect(onStatus).toHaveBeenLastCalledWith(
      expect.objectContaining({ ready: true, written: false }),
    );
  });

  it('takes no reply while the deck is outdated', async () => {
    const onStatus = vi.fn<(status: CardStatus) => void>();
    const { props } = runtime([planJson(titlesOf(3)), deckJson(3)]);
    const card = (modelStamp: string) => (
      <DeckGenerator
        {...props}
        modelStamp={modelStamp}
        variant="card"
        entry={{ brief: '季度复盘', count: 3 }}
        onStatus={onStatus}
      />
    );
    const { rerender } = render(card('model'));
    await userEvent.click(await screen.findByRole('button', { name: '按规划生成整套 PPT' }));
    await screen.findByRole('button', { name: '插入当前演示稿末尾' });
    expect(onStatus).toHaveBeenLastCalledWith(expect.objectContaining({ ready: true }));
    // Another model: the deck waits for a rebuild, as on the page, and offers no reply.
    rerender(card('another model'));
    await waitFor(() =>
      expect(onStatus).toHaveBeenLastCalledWith(
        expect.objectContaining({ ready: false, title: '演示稿' }),
      ),
    );
  });

  it('inserts the deck at once in a card', async () => {
    const onStatus = vi.fn<(status: CardStatus) => void>();
    const { props, access } = runtime([planJson(titlesOf(3)), deckJson(3)]);
    render(
      <DeckGenerator
        {...props}
        variant="card"
        entry={{ brief: '季度复盘', count: 3 }}
        onStatus={onStatus}
      />,
    );
    await screen.findByRole('button', { name: '按规划生成整套 PPT' });
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    await userEvent.click(await screen.findByRole('button', { name: '插入当前演示稿末尾' }));
    await waitFor(() => expect(access.insert).toHaveBeenCalledTimes(1));
    expect(access.insert).toHaveBeenCalledWith('rendered-pptx', 3, target);
    expect(screen.queryByRole('button', { name: /确认插入/ })).toBeNull();
    expect(onStatus).toHaveBeenLastCalledWith(expect.objectContaining({ written: true }));
  });

  it('refines the deck and the plan through the handle', async () => {
    const handle = createRef<CardHandle>();
    const { props, request } = runtime([
      planJson(titlesOf(3)),
      planJson(['开场', '风险', '行动']),
      deckJson(3),
      deckJson(3, '更简洁的第'),
    ]);
    render(
      <DeckGenerator
        {...props}
        variant="card"
        entry={{ brief: '季度复盘', count: 3 }}
        handle={handle}
      />,
    );
    await screen.findByRole('button', { name: '按规划生成整套 PPT' });
    await act(() => handle.current!.reply('加入风险'));
    expect(lastUserText(request.mock.calls[1][0])).toContain('加入风险');
    expect(screen.getByLabelText('第 2 页结论')).toHaveValue('风险');
    await userEvent.click(screen.getByRole('button', { name: '按规划生成整套 PPT' }));
    await screen.findByRole('button', { name: '插入当前演示稿末尾' });
    await act(() => handle.current!.reply('更简洁'));
    expect(lastUserText(request.mock.calls[3][0])).toContain('更简洁');
    expect(await screen.findByDisplayValue('更简洁的第 1 页')).toBeInTheDocument();
  });

  it('keeps the design outside a card', async () => {
    let design: DeckDesign = DEFAULT_DESIGN;
    const onDesignChange = vi.fn((update: (previous: DeckDesign) => DeckDesign) => {
      design = update(design);
    });
    const { props } = runtime([planJson(titlesOf(3)), planJson(titlesOf(3))]);
    const first = render(
      <DeckGenerator
        {...props}
        variant="card"
        entry={{ brief: '季度复盘', count: 3 }}
        design={design}
        onDesignChange={onDesignChange}
      />,
    );
    await screen.findByRole('button', { name: '按规划生成整套 PPT' });
    await userEvent.click(screen.getByRole('button', { name: '设计' }));
    await userEvent.click(screen.getByRole('radio', { name: '醒目' }));
    expect(onDesignChange).toHaveBeenCalled();
    expect(design.theme.style).toBe('bold');
    first.unmount();
    render(
      <DeckGenerator
        {...props}
        variant="card"
        entry={{ brief: '下季度计划', count: 3 }}
        design={design}
        onDesignChange={onDesignChange}
      />,
    );
    await userEvent.click(screen.getByRole('button', { name: '设计' }));
    expect(screen.getByRole('radio', { name: '醒目' })).toBeChecked();
  });

  it('leaves the page variant unchanged', () => {
    const { props } = runtime([]);
    render(<DeckGenerator {...props} />);
    expect(screen.getByLabelText('演示要求')).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '规划页面' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '生成整套 PPT' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '模板' })).toBeInTheDocument();
  });
});

describe('the slide-change card', () => {
  const twoTitles = JSON.stringify({
    summary: '标题更短',
    changes: [
      { slideId: 'demo-1', shapeId: 'title', text: '回顾' },
      { slideId: 'demo-2', shapeId: 'title', text: '挑战' },
    ],
  });

  it('a proposal from a whole-deck read can be applied', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('all');
    const apply = vi.spyOn(access, 'apply');
    const { props, request } = runtime([twoTitles], access);
    render(<PresentationEdit {...props} variant="card" entry={{ words: '标题改短', snapshot }} />);
    const button = await screen.findByRole('button', { name: '应用所选 2 项改动' });
    expect(lastUserText(request.mock.calls[0][0])).toContain('标题改短');
    expect(screen.queryByLabelText('编辑要求')).toBeNull();
    expect(button).toBeEnabled();
    await userEvent.click(button);
    await waitFor(() => expect(apply).toHaveBeenCalledTimes(1));
    expect(screen.queryByRole('button', { name: '确认应用改动' })).toBeNull();
  });

  // The card has no Read button: Send reads the slides, so its refusals send you back there.
  it('asks for the slides and Send again when the presentation changed under it', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('selected');
    const { props, errors, request } = runtime([], { ...access, sameDocument: () => false });
    render(
      <PresentationEdit
        {...props}
        variant="card"
        entry={{ words: '把整稿背景改为米白色', snapshot }}
      />,
    );
    await waitFor(() => expect(errors).toHaveBeenCalled());
    expect(errors.mock.calls[0][0].message).toBe('当前演示稿已切换。请重新选中页面后再发送。');
    expect(request).not.toHaveBeenCalled();
  });

  it('asks for every slide and Send again before a model edits a deck previewed locally', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('selected');
    const { props, errors, request } = runtime([], access);
    const handle = createRef<CardHandle>();
    render(
      <PresentationEdit
        {...props}
        variant="card"
        entry={{ words: '把整稿背景改为米白色', snapshot }}
        handle={handle}
      />,
    );
    await screen.findByRole('button', { name: /^应用所选 \d+ 项改动$/ });
    await act(() => handle.current!.reply('精简每页的标题'));
    expect(request).not.toHaveBeenCalled();
    expect(errors.mock.calls[0][0].message).toBe(
      '跨页背景已在本机预览。要让模型继续编辑整稿，请在缩略图中选中全部页面后重新发送。',
    );
  });

  it('asks before an Apply that changes the slide order', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('all');
    const apply = vi.spyOn(access, 'apply');
    const reorder = JSON.stringify({
      summary: '调整页序',
      changes: [],
      slideOrder: ['demo-2', 'demo-1', 'demo-3'],
    });
    const { props } = runtime([reorder], access);
    render(
      <PresentationEdit {...props} variant="card" entry={{ words: '调换前两页', snapshot }} />,
    );
    await userEvent.click(await screen.findByRole('button', { name: '应用所选 1 项改动' }));
    expect(screen.getByRole('button', { name: '确认应用改动' })).toBeInTheDocument();
    expect(apply).not.toHaveBeenCalled();
  });
});

describe('the chart card', () => {
  it("sends the person's words with the first chart recommendation", async () => {
    const recommendation = JSON.stringify({ type: 'line', title: '销售趋势', reason: '看趋势' });
    const { props, request, access } = runtime([recommendation]);
    render(
      <DataChart
        {...props}
        variant="card"
        entry={{ words: '用折线图看趋势', source: 'paste', pasted: 'Month,Sales\nJan,1\nFeb,2' }}
      />,
    );
    await waitFor(() => expect(request).toHaveBeenCalledTimes(1));
    expect(lastUserText(request.mock.calls[0][0])).toContain('"instruction":"用折线图看趋势"');
    expect(screen.queryByLabelText('含表头的数据')).toBeNull();
    await userEvent.click(await screen.findByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(access.insert).toHaveBeenCalledTimes(1));
    expect(screen.queryByRole('button', { name: '确认插入图表页' })).toBeNull();
  });
});
