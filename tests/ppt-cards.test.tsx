import { createRef } from 'react';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { act, render, screen, waitFor, within } from '@testing-library/react';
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
import { setUiLanguage } from '../src/i18n';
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
const BUILD = /^按规划生成 \d+ 页$/;
const PLAN_ROW = /^第 \d+ 页 /;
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

beforeEach(() => {
  vi.clearAllMocks();
  setUiLanguage('zh-CN');
});

describe('the deck card', () => {
  it('starts a deck card with a plan from the entry', async () => {
    const { props, request } = runtime([planJson(titlesOf(10))]);
    render(
      <DeckGenerator {...props} variant="card" entry={{ brief: '季度经营汇报', count: 10 }} />,
    );
    await waitFor(() => expect(request).toHaveBeenCalledTimes(1));
    expect(request.mock.calls[0][0]).toEqual(planMessages(props.context, '季度经营汇报', 10));
    expect(await screen.findAllByRole('button', { name: PLAN_ROW })).toHaveLength(10);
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
    await screen.findByRole('button', { name: BUILD });
    await userEvent.click(screen.getByRole('button', { name: BUILD }));
    const insert = await screen.findByRole('button', { name: '插入当前演示稿末尾' });
    expect(insert).toBeEnabled();
    // The button says where the slides go; a note would only repeat it.
    expect(screen.queryByText('新页面添加在当前演示稿末尾。')).toBeNull();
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
    await userEvent.click(await screen.findByRole('button', { name: BUILD }));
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
    await screen.findByRole('button', { name: BUILD });
    await userEvent.click(screen.getByRole('button', { name: BUILD }));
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
    await screen.findByRole('button', { name: BUILD });
    await act(() => handle.current!.reply('加入风险'));
    expect(lastUserText(request.mock.calls[1][0])).toContain('加入风险');
    expect(screen.getByRole('button', { name: /^第 2 页 / })).toHaveTextContent('风险');
    await userEvent.click(screen.getByRole('button', { name: BUILD }));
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
    await screen.findByRole('button', { name: BUILD });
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

  /** Plans and builds a three-slide deck in a card. */
  async function buildCard(access = hostAccess()) {
    const { props } = runtime([planJson(titlesOf(3)), deckJson(3)], access);
    render(<DeckGenerator {...props} variant="card" entry={{ brief: '季度复盘', count: 3 }} />);
    await userEvent.click(await screen.findByRole('button', { name: BUILD }));
    return within(await screen.findByRole('region', { name: '整稿预览' }));
  }
  const follows = (first: Element, second: Element) =>
    Boolean(first.compareDocumentPosition(second) & Node.DOCUMENT_POSITION_FOLLOWING);

  it("shows a deck's slide, then its thumbnails, tools and the slide's fields", async () => {
    const deck = await buildCard();
    const order = [
      deck.getByRole('figure', { name: '第 1 页预览' }),
      deck.getByRole('list', { name: '幻灯片缩略图' }),
      deck.getByRole('group', { name: '整稿工具' }),
      deck.getByRole('heading', { name: '修改第 1 页' }),
      deck.getByText('页面规划（3 页）'),
    ];
    order.slice(1).forEach((part, i) => expect(follows(order[i], part)).toBe(true));
    expect(
      within(order[2] as HTMLElement)
        .getAllByRole('button')
        .map((button) => button.textContent),
    ).toEqual(['设计', '换主题', '布局', '检查']);
    // The thumbnails choose the slide: no second picker, and no second heading.
    expect(deck.queryByRole('combobox', { name: '预览页面' })).toBeNull();
    expect(deck.queryByRole('button', { name: '下一页' })).toBeNull();
    expect(deck.queryByRole('heading', { name: '整稿预览' })).toBeNull();
    // The slide's fields and the plan start folded.
    for (const part of [order[3], order[4]])
      expect(part.closest('details')).not.toHaveAttribute('open');
    await userEvent.click(deck.getByRole('button', { name: /^第 2 页：/ }));
    expect(deck.getByRole('heading', { name: '修改第 2 页' })).toBeInTheDocument();
  });

  it('starts a new deck with its slide, not with the panel left open on the plan', async () => {
    const { props } = runtime([planJson(titlesOf(3)), deckJson(3)]);
    render(<DeckGenerator {...props} variant="card" entry={{ brief: '季度复盘', count: 3 }} />);
    const build = await screen.findByRole('button', { name: BUILD });
    await userEvent.click(screen.getByRole('button', { name: '设计' }));
    expect(screen.getByRole('region', { name: '设计' })).toBeInTheDocument();
    await userEvent.click(build);
    await screen.findByRole('region', { name: '整稿预览' });
    expect(screen.queryByRole('region', { name: '设计' })).toBeNull();
  });

  it("names a deck's card by its title, which can be changed", async () => {
    await buildCard();
    expect(screen.getByRole('heading', { name: '季度复盘' })).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '修改文件标题' }));
    await userEvent.keyboard('三季度汇报{Enter}');
    expect(screen.getByRole('heading', { name: '三季度汇报' })).toBeInTheDocument();
  });

  it("opens the slide's fields from a finding, and focuses its thumbnail", async () => {
    const deck = await buildCard();
    await userEvent.click(deck.getByRole('button', { name: '检查' }));
    await userEvent.click(deck.getByRole('button', { name: /^3\. / }));
    const heading = deck.getByRole('heading', { name: '修改第 3 页' });
    expect(heading.closest('details')).toHaveAttribute('open');
    expect(deck.getByRole('heading', { name: '检查结果' })).toBeInTheDocument();
    await waitFor(() => expect(deck.getByRole('button', { name: /^第 3 页：/ })).toHaveFocus());
  });

  it('leads with the next way to use a deck where slides can’t be inserted', async () => {
    const access = hostAccess();
    access.capabilities.insert = false;
    await buildCard(access);
    const bar = within(screen.getByRole('group', { name: '使用这份草稿' }));
    expect(bar.getByRole('button', { name: '在 PowerPoint 中打开' })).toBeEnabled();
    expect(bar.queryByRole('button', { name: '插入当前演示稿末尾' })).toBeNull();
    expect(bar.getByText(/此入口无法将完整页面插入当前稿/)).toBeInTheDocument();
    // Download is one click away, not behind the arrow.
    expect(screen.getAllByRole('button', { name: '下载完整 PPT' })).toHaveLength(1);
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

  it('counts what was made, names what wasn’t, and lists what PowerPoint set itself', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('all');
    vi.spyOn(access, 'apply').mockResolvedValue({
      left: [
        { slideId: 'demo-2', shapeId: 'title', why: 'changed' },
        { slideId: 'demo-3', why: 'refused' },
      ],
      differs: [{ slideId: 'demo-1', shapeId: 'title', key: 'fontSize', now: 12.6 }],
    });
    const plan = JSON.parse(twoTitles);
    Object.assign(plan.changes[0], { fontSize: 14 });
    plan.actions = [
      { kind: 'background', slideId: 'demo-3', fill: { kind: 'solid', color: '#FAF8F2' } },
    ];
    const { props } = runtime([JSON.stringify(plan)], access);
    const onStatus = vi.fn<(status: CardStatus) => void>();
    const card = () => (
      <PresentationEdit
        {...props}
        variant="card"
        entry={{ words: '改短', snapshot }}
        onStatus={onStatus}
      />
    );
    const { rerender } = render(card());
    await userEvent.click(await screen.findByRole('button', { name: '应用所选 3 项改动' }));
    await waitFor(() =>
      expect(onStatus).toHaveBeenLastCalledWith(
        expect.objectContaining({ written: true, count: '1 项改动' }),
      ),
    );
    expect(
      screen
        .getByText(
          '没有应用 2 项：第 2 页 · 标题（发送后改过）、第 3 页 · 页面背景（PowerPoint 没有接受）',
        )
        .closest('[role="status"]'),
    ).toHaveClass('result-check--warning');
    // A size PowerPoint fitted is worth a look, not an alarm.
    const adjusted = screen.getByText('PowerPoint 调整了 1 处');
    const list = adjusted.closest('details')!;
    expect(list).not.toHaveAttribute('open');
    await userEvent.click(adjusted);
    expect(within(list).getByText('第 1 页 · 标题：字号 12.6 磅，方案为 14 磅')).toBeVisible();
    expect(within(list).getByText('文字框放不下时，PowerPoint 会自动缩小字号。')).toBeVisible();
    act(() => setUiLanguage('en'));
    rerender(card());
    expect(
      screen.getByText(
        '2 not applied: Slide 2 · 标题 (changed after you sent), Slide 3 · Background (PowerPoint didn’t accept it)',
      ),
    ).toBeInTheDocument();
    expect(screen.getByText('PowerPoint adjusted 1 value')).toBeInTheDocument();
    expect(screen.getByText('Slide 1 · 标题: font size 12.6 pt, not 14 pt')).toBeInTheDocument();
  });

  it('opens the list when words came out differently', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('all');
    vi.spyOn(access, 'apply').mockResolvedValue({
      left: [],
      differs: [{ slideId: 'demo-1', shapeId: 'title', key: 'text', now: '回' }],
    });
    const { props } = runtime([twoTitles], access);
    render(<PresentationEdit {...props} variant="card" entry={{ words: '改短', snapshot }} />);
    await userEvent.click(await screen.findByRole('button', { name: '应用所选 2 项改动' }));
    const line = await screen.findByText('第 1 页 · 标题：文字与方案不同，请检查');
    expect(screen.queryByText(/没有应用/)).toBeNull();
    expect(line.closest('details')).toHaveAttribute('open');
  });

  it('shows no more than five that weren’t applied, and counts the rest', async () => {
    const access = createDemoPresentation(vi.fn());
    const snapshot = await access.read('all');
    const slide = snapshot.slides[0];
    slide.shapes = Array.from({ length: 8 }, (_, i) => ({
      ...slide.shapes[0],
      id: `box-${i}`,
      name: `文本框 ${i + 1}`,
    }));
    const changes = slide.shapes.map(({ id }) => ({ slideId: slide.id, shapeId: id, text: '短' }));
    vi.spyOn(access, 'apply').mockResolvedValue({
      left: changes
        .slice(0, 7)
        .map(({ slideId, shapeId }) => ({ slideId, shapeId, why: 'deleted' })),
      differs: [],
    });
    const { props } = runtime([JSON.stringify({ summary: '改短', changes })], access);
    render(<PresentationEdit {...props} variant="card" entry={{ words: '改短', snapshot }} />);
    await userEvent.click(await screen.findByRole('button', { name: '应用所选 8 项改动' }));
    expect(await screen.findByText(/^没有应用 7 项：/)).toHaveTextContent(
      /文本框 5（已删除） 等 7 项$/,
    );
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
