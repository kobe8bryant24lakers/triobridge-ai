import { act, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { createRef } from 'react';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type {
  CardHandle,
  CardStatus,
  PresentationRuntime,
} from '../src/components/presentation-runtime';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { redesignMessages, redesignOf, type Redesign } from '../src/presentation/redesign';
import { DEFAULT_THEME, renderDeck } from '../src/presentation/render';
import type {
  PresentationAccess,
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapeState,
} from '../src/presentation/types';

vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn().mockResolvedValue('rendered-pptx'),
}));

const shape = (id: string, text: string | undefined, top: number, change = {}): ShapeState => ({
  id,
  name: id,
  type: text === undefined ? 'Image' : 'TextBox',
  left: 40,
  top,
  width: 400,
  height: 40,
  ...(text !== undefined && {
    text,
    role: 'body' as const,
    font: { name: 'Georgia', size: 16, color: '#333333', bold: false },
  }),
  ...change,
});
const snapshot: PresentationSnapshot = {
  scope: 'selected',
  slideIds: ['s1', 's2', 's3', 's4', 's5'],
  selectedShapeIds: [],
  size: { width: 720, height: 405 },
  skipped: 1,
  slides: [
    {
      id: 's4',
      index: 3,
      title: '三季度经营',
      background: { kind: 'solid', color: '#FFFFFF' },
      shapes: [
        shape('t', '三季度经营', 20, {
          role: 'title',
          font: { name: 'Georgia', size: 30, color: '#8C2F1B', bold: true },
        }),
        shape('a', '营收 Q1 10 万元，Q2 12 万元，Q3 15 万元', 100),
        shape('b', '客单价 36 元', 160),
        shape('p', undefined, 200),
        shape('f', '来源：收银系统', 385, { role: 'footer' }),
      ],
    },
  ],
};
const redesign = (words = '') => redesignOf(snapshot, words, DEFAULT_THEME);

const slide = (title: string, change: object = {}) => ({
  title,
  layout: 'dashboard',
  metrics: [
    { label: '三季度营收', value: '15 万元', detail: '' },
    { label: '客单价', value: '36 元', detail: '' },
  ],
  chart: { type: 'column', tableId: 'text-1', category: 0, series: [1], unit: '万元' },
  notes: '讲解',
  sources: [],
  ...change,
});
const reply = (...slides: object[]) =>
  JSON.stringify({
    title: '三季度经营',
    slides,
    tables: [
      {
        id: 'text-1',
        name: '营收',
        headers: ['季度', '营收（万元）'],
        rows: [
          ['Q1', 10],
          ['Q2', 12],
          ['Q3', 15],
        ],
      },
    ],
  });
const text = (title: string, bullets: string[], notes = '讲解') => ({
  title,
  layout: 'bullets',
  bullets,
  notes,
  sources: [],
});

const target: PresentationInsertTarget = {
  slideIds: ['s1', 's2', 's3', 's4', 's5'],
  size: { width: 720, height: 405 },
};
function hostAccess(change: Partial<PresentationAccess> = {}): PresentationAccess {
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
    ...change,
  };
}

function renderCard(
  responses: string[],
  { from = redesign(), access = hostAccess(), brief = '重做这一页' } = {} as {
    from?: Redesign;
    access?: PresentationAccess;
    brief?: string;
  },
) {
  const request = vi.fn<PresentationRuntime['request']>();
  responses.forEach((response) => request.mockResolvedValueOnce(response));
  const errors = vi.fn();
  const labels: string[] = [];
  const onStatus = vi.fn<(status: CardStatus) => void>();
  const handle = createRef<CardHandle>();
  const context = { materials: [from.source], includeImages: false };
  render(
    <DeckGenerator
      context={context}
      access={access}
      busy={false}
      demo={false}
      modelStamp="model"
      request={request}
      notify={vi.fn()}
      run={async (label, work) => {
        labels.push(label);
        try {
          await work(new AbortController().signal);
        } catch (error) {
          errors((error as Error).message);
        }
      }}
      variant="card"
      entry={{ brief, count: 1, redesign: from }}
      handle={handle}
      onStatus={onStatus}
    />,
  );
  return { request, errors, labels, onStatus, handle, access, context, from };
}
const card = () => screen.findByRole('region', { name: '重做的页' });
const systemOf = (messages: ChatMessage[]) => String(messages[0].content);
const INSERT = '插入到第 4 页后';
const drawn = () => vi.mocked(renderDeck).mock.calls.slice(-1)[0];

beforeEach(() => {
  vi.clearAllMocks();
  act(() => setUiLanguage('zh-CN'));
});

describe('the card for slides made again', () => {
  it('asks once, and shows the slide with no plan to approve', async () => {
    const { request, onStatus, context, from } = renderCard([reply(slide('营收连续两季增长'))]);
    const shown = within(await card());
    expect(request).toHaveBeenCalledTimes(1);
    expect(request.mock.calls[0][0]).toEqual(redesignMessages(context, '重做这一页', from));
    expect(shown.getByRole('figure', { name: '第 1 页预览' })).toBeInTheDocument();
    expect(screen.queryByText(/页面规划/)).toBeNull();
    // One slide needs no thumbnails to choose from.
    expect(shown.queryByRole('list', { name: '幻灯片缩略图' })).toBeNull();
    await waitFor(() =>
      expect(onStatus).toHaveBeenLastCalledWith(
        expect.objectContaining({ title: '重做的页', count: '1 页', ready: true, written: false }),
      ),
    );
  });

  it('goes in after the slide it was made from, whatever is selected by then', async () => {
    const { access, onStatus } = renderCard([reply(slide('营收连续两季增长'))]);
    await card();
    // The button says where; the note says what it leaves alone.
    expect(screen.getByText('原页保留，后面的页顺延。')).toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: INSERT }));
    await waitFor(() => expect(access.insert).toHaveBeenCalledTimes(1));
    expect(access.prepareInsert).toHaveBeenCalledWith();
    expect(access.insert).toHaveBeenCalledWith('rendered-pptx', 1, target, 's4');
    // Drawn as the slides around it: their fonts, colours, footer and page size.
    const [, , theme, size] = drawn();
    expect(theme).toMatchObject({
      font: 'Georgia',
      titleInk: '#8C2F1B',
      accent: '#8C2F1B',
      background: '#FFFFFF',
      footer: '来源：收银系统',
    });
    expect(size).toEqual({ width: 720, height: 405 });
    await waitFor(() =>
      expect(onStatus).toHaveBeenLastCalledWith(expect.objectContaining({ written: true })),
    );
  });

  it('offers other places behind the main button', async () => {
    const { access } = renderCard([reply(slide('一'))]);
    await card();
    // A slide or two aren't a full deck.
    expect(screen.getByRole('button', { name: '下载重做的页' })).toBeEnabled();
    await userEvent.click(screen.getByRole('button', { name: '更多使用方式' }));
    expect(screen.getAllByRole('menuitem').map(({ textContent }) => textContent)).toEqual([
      '插入到选中页后',
      '插入当前演示稿末尾',
      '在 PowerPoint 中打开',
    ]);
    await userEvent.click(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' }));
    await waitFor(() => expect(access.insert).toHaveBeenCalledWith('rendered-pptx', 1, target));
  });

  it('writes nothing once the original is gone, and says where else it can go', async () => {
    const access = hostAccess({
      prepareInsert: vi.fn().mockResolvedValue({ ...target, slideIds: ['s1', 's2'] }),
    });
    const { errors } = renderCard([reply(slide('一'))], { access });
    await card();
    await userEvent.click(screen.getByRole('button', { name: INSERT }));
    await waitFor(() => expect(errors).toHaveBeenCalledTimes(1));
    expect(errors.mock.calls[0][0]).toBe(
      '原第 4 页已不在演示稿中，没有插入。可以在按钮旁的菜单中选择其他位置。',
    );
    expect(access.insert).not.toHaveBeenCalled();
  });

  it('writes nothing into another presentation whose slides have the same numbers', async () => {
    const elsewhere = { ...target };
    const access = hostAccess({
      prepareInsert: vi.fn().mockResolvedValueOnce(elsewhere).mockResolvedValue(target),
      sameDocument: (read, place) => read === snapshot && place === target,
    });
    const { errors } = renderCard([reply(slide('一'))], { access });
    await card();
    await userEvent.click(screen.getByRole('button', { name: INSERT }));
    await waitFor(() => expect(errors).toHaveBeenCalledTimes(1));
    expect(errors.mock.calls[0][0]).toContain('当前演示稿已切换或另存，没有插入');
    expect(access.insert).not.toHaveBeenCalled();
    // Back in the first one, it goes in. The place says where it is, so nothing is read again.
    await userEvent.click(screen.getByRole('button', { name: INSERT }));
    await waitFor(() => expect(access.insert).toHaveBeenCalledTimes(1));
    expect(access.read).not.toHaveBeenCalled();
  });

  it('says what became of the figures, and what was left behind', async () => {
    renderCard([
      reply(
        text('营收连续两季增长', ['Q3 营收 15 万元', 'Q2 12 万元', '同比 +8%'], '客单价 36 元'),
      ),
    ]);
    const shown = within(await card());
    expect(shown.getByText('草稿缺少：10')).toBeInTheDocument();
    expect(shown.getByText('只在备注里：36')).toBeInTheDocument();
    expect(shown.getByText('原文中没有：8%')).toBeInTheDocument();
    expect(shown.getByText('原页的 1 张图片没有带过来，需要时从原页复制。')).toBeInTheDocument();
  });

  it('says when every figure was kept, in English too', async () => {
    act(() => setUiLanguage('en'));
    const { labels, handle } = renderCard([reply(slide('Growth')), reply(slide('Growth'))]);
    const shown = within(await screen.findByRole('region', { name: 'Redesigned slides' }));
    expect(shown.getByText('All 4 figures kept')).toBeInTheDocument();
    expect(screen.getByText('The original stays; later slides move down.')).toBeInTheDocument();
    expect(screen.getByRole('button', { name: 'Insert after slide 4' })).toBeEnabled();
    // While it waits it speaks of slides, not of a deck.
    await act(() => handle.current!.reply('Shorter title'));
    expect(labels).toEqual(['Redesigning the slides', 'Refining the slides']);
  });

  it('takes another number of slides from a reply, and keeps one in view', async () => {
    const three = reply(slide('一'), text('二', ['Q1 10']), text('三', ['Q2 12']));
    const { handle, request, onStatus } = renderCard([three, reply(slide('合并后'))]);
    await card();
    await userEvent.click(await screen.findByRole('button', { name: '第 3 页：三' }));
    expect(screen.getByRole('figure', { name: '第 3 页预览' })).toBeInTheDocument();
    await act(() => handle.current!.reply('合并成一页'));
    expect(systemOf(request.mock.calls[1][0])).toContain('恰好 1 页');
    expect(screen.getByRole('figure', { name: '第 1 页预览' })).toBeInTheDocument();
    expect(screen.getByRole('heading', { name: '合并后' })).toBeInTheDocument();
    await waitFor(() =>
      expect(onStatus).toHaveBeenLastCalledWith(expect.objectContaining({ count: '1 页' })),
    );
  });

  it('asks for the number of slides the words name', async () => {
    const { request } = renderCard([reply(slide('一'), slide('二'))], {
      from: redesign('把这页拆成两页'),
      brief: '把这页拆成两页',
    });
    await card();
    expect(systemOf(request.mock.calls[0][0])).toContain('恰好 2 页');
    expect(screen.getAllByRole('button', { name: /^第 \d 页：/ })).toHaveLength(2);
  });

  it('changes its look and goes back to the original’s', async () => {
    renderCard([reply(slide('一'))]);
    await card();
    await userEvent.click(screen.getByRole('button', { name: '设计' }));
    const design = within(screen.getByRole('region', { name: '设计' }));
    expect(design.getByText('沿用原页的字体、颜色和页面尺寸。')).toBeInTheDocument();
    // The page is the open presentation's: there is no size to choose.
    expect(design.queryByRole('heading', { name: '尺寸' })).toBeNull();
    expect(design.queryByRole('button', { name: '改回原页的样式' })).toBeNull();
    await userEvent.click(design.getByRole('radio', { name: '醒目' }));
    await userEvent.click(design.getByRole('button', { name: '改回原页的样式' }));
    expect(design.getByRole('radio', { name: '简约' })).toBeChecked();
    await userEvent.click(screen.getByRole('button', { name: INSERT }));
    await waitFor(() => expect(renderDeck).toHaveBeenCalled());
    expect(drawn()[2]).toMatchObject({ style: 'minimal', footer: '来源：收银系统' });
  });

  it('keeps the footer when the theme changes', async () => {
    renderCard([reply(slide('一'))]);
    await card();
    await userEvent.click(screen.getByRole('button', { name: '设计' }));
    await userEvent.click(screen.getByRole('radio', { name: '醒目' }));
    await userEvent.click(screen.getByRole('button', { name: INSERT }));
    await waitFor(() => expect(renderDeck).toHaveBeenCalled());
    expect(drawn()[2]).toMatchObject({ style: 'bold', footer: '来源：收银系统' });
  });

  it('asks for no source: the slide it was made from is one', async () => {
    renderCard([reply(slide('一'))]);
    const shown = within(await card());
    await userEvent.click(shown.getByRole('button', { name: '检查' }));
    expect(shown.queryByText(/核实来源/)).toBeNull();
    await userEvent.click(shown.getByRole('heading', { name: '修改第 1 页' }));
    expect(shown.getByText('来源：原第 4 页')).toBeInTheDocument();
  });

  it('is not shown for a reply that could not be read', async () => {
    const { errors, onStatus } = renderCard([
      reply(slide('一'), slide('二'), slide('三'), slide('四')),
    ]);
    await waitFor(() => expect(errors).toHaveBeenCalledTimes(1));
    expect(errors.mock.calls[0][0]).toContain('最多 3 页');
    expect(screen.queryByRole('region', { name: '重做的页' })).toBeNull();
    await waitFor(() =>
      expect(onStatus).toHaveBeenLastCalledWith(
        expect.objectContaining({ title: '重做的页', ready: false }),
      ),
    );
  });
});
