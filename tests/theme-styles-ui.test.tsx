import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { ThemeDesigner } from '../src/components/ThemeDesigner';
import { DeckGenerator } from '../src/components/DeckGenerator';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { renderDeck } from '../src/presentation/render';
import { templateBytes } from './template-fixture';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { builtInThemes } from '../src/presentation/design-themes';
import { setUiLanguage } from '../src/i18n';

// Spy on exports and skip the browser download.
vi.mock('../src/presentation/render', async (original) => {
  const actual = await original<typeof import('../src/presentation/render')>();
  return { ...actual, renderDeck: vi.fn(actual.renderDeck), downloadPresentation: vi.fn() };
});

// Choosing classic, bold and minimal deck styles (piece 3c-2).
beforeEach(() => {
  setUiLanguage('zh-CN');
  localStorage.clear();
});

const slides = [
  { title: '季度复盘', layout: 'cover', subtitle: '经营团队', notes: '开场', sources: [] },
  { title: '响应更快', layout: 'bullets', bullets: ['八小时内回复'], notes: '', sources: [] },
];
function setup() {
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
  return render(<DeckGenerator {...runtime} />);
}
async function generate() {
  fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '季度复盘' } });
  fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: '2' } });
  await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
  return within(await screen.findByRole('region', { name: '整稿预览' }));
}
/** The first drawn element of the cover in the main preview. */
const coverBackdrop = (preview: ReturnType<typeof within>) =>
  (preview.getByRole('figure', { name: '第 1 页预览' }) as HTMLElement).querySelector(
    '.slide-canvas-stage > div',
  ) as HTMLElement;
// The deck settings sit in the toolbar's 模板 and 样式 panels, one open at a time.
async function open(name: '模板' | '样式') {
  const toggle = screen.getByRole('button', { name });
  if (toggle.getAttribute('aria-expanded') !== 'true') await userEvent.click(toggle);
}
const chooseTemplate = async (name: string) => {
  await open('模板');
  fireEvent.change(screen.getByLabelText('选择模板文件'), {
    target: { files: [new File([await templateBytes({})], name)] },
  });
  await screen.findByText(new RegExp('正在使用模板：' + name.replace(/\.potx$/, '')));
};

describe('deck styles in quick themes', () => {
  it("names each theme's style on its card and asks the model for one", async () => {
    const request = vi.fn(async () => JSON.stringify({ themes: builtInThemes() }));
    const runtime: PresentationRuntime = {
      busy: false,
      demo: false,
      notify: vi.fn(),
      run: async (_label, work) => work(new AbortController().signal),
      request,
      context: { materials: [], includeImages: false },
      modelStamp: 'x',
    };
    render(<ThemeDesigner runtime={runtime} samples={[{ title: '季度复盘' }]} onApply={vi.fn()} />);
    await userEvent.click(screen.getByRole('button', { name: '快速换主题' }));
    const card = (name: string) => screen.getByRole('radio', { name }).closest('label')!;
    expect(card('蓝色简报').textContent).toContain('经典');
    expect(card('夜间讲堂').textContent).toContain('醒目');
    expect(card('纸本阅读').textContent).toContain('简约');
    await userEvent.type(screen.getByLabelText('风格要求'), '稳重');
    await userEvent.click(screen.getByRole('button', { name: '按描述生成三套' }));
    const system = (request.mock.calls[0] as unknown[][])[0] as { content: string }[];
    expect(system[0].content).toContain('style');
  });
});

describe('data bars on the quick-theme tiles', () => {
  it('keeps the first bar visible on a bold tile, which is filled with the accent', async () => {
    const runtime: PresentationRuntime = {
      busy: false,
      demo: false,
      notify: vi.fn(),
      run: async (_label, work) => work(new AbortController().signal),
      request: vi.fn(),
      context: { materials: [], includeImages: false },
      modelStamp: 'x',
    };
    const values = [
      { label: '上一轮', value: 72 },
      { label: '首批', value: 90 },
    ];
    render(
      <ThemeDesigner runtime={runtime} samples={[{ title: '通过率', values }]} onApply={vi.fn()} />,
    );
    await userEvent.click(screen.getByRole('button', { name: '快速换主题' }));
    const tile = (name: string) =>
      screen
        .getByRole('radio', { name })
        .closest('label')!
        .querySelector('.theme-tile') as HTMLElement;
    const bars = (name: string) =>
      [...tile(name).querySelectorAll<HTMLElement>('.theme-data i')].map(
        (bar) => bar.style.backgroundColor,
      );
    const bold = tile('夜间讲堂');
    expect(bars('夜间讲堂')).toHaveLength(2);
    expect(bars('夜间讲堂')[0]).not.toBe(bold.style.backgroundColor);
    expect(bars('夜间讲堂')[1]).not.toBe(bold.style.backgroundColor);
    // Classic and minimal tiles keep the accent bar on their light ground.
    expect(bars('蓝色简报')[0]).not.toBe(tile('蓝色简报').style.backgroundColor);
  });
});

describe('choosing a deck style in 样式', () => {
  it('redraws the cover in the chosen style', async () => {
    setup();
    const preview = await generate();
    expect(parseFloat(coverBackdrop(preview).style.width)).toBeCloseTo(345.6, 3); // the classic band
    await open('样式');
    await userEvent.click(screen.getByRole('radio', { name: '醒目' }));
    expect(parseFloat(coverBackdrop(preview).style.width)).toBeCloseTo(960, 3); // the whole slide
    await userEvent.click(screen.getByRole('radio', { name: '经典' }));
    expect(parseFloat(coverBackdrop(preview).style.width)).toBeCloseTo(345.6, 3);
  });

  it("takes a quick theme's style", async () => {
    setup();
    await generate();
    await userEvent.click(screen.getByRole('button', { name: '快速换主题' }));
    await userEvent.click(screen.getByRole('radio', { name: '夜间讲堂' }));
    await userEvent.click(screen.getByRole('button', { name: '更新整稿预览' }));
    await open('样式');
    expect(screen.getByRole('radio', { name: '醒目' })).toBeChecked();
  });

  it('keeps the chosen style when a template is picked or used again', async () => {
    const { unmount } = setup();
    await open('样式');
    await userEvent.click(screen.getByRole('radio', { name: '简约' }));
    await chooseTemplate('公司模板.potx');
    await open('样式');
    expect(screen.getByRole('radio', { name: '简约' })).toBeChecked();
    unmount();
    setup();
    await open('样式');
    await userEvent.click(screen.getByRole('radio', { name: '醒目' }));
    await open('模板');
    await userEvent.click(screen.getByRole('button', { name: '使用上次的模板：公司模板' }));
    await open('样式');
    expect(screen.getByRole('radio', { name: '醒目' })).toBeChecked();
  });

  it('exports in the chosen style', async () => {
    setup();
    const preview = await generate();
    await open('样式');
    await userEvent.click(screen.getByRole('radio', { name: '简约' }));
    await userEvent.click(preview.getByRole('button', { name: '下载完整 PPT' }));
    await vi.waitFor(() =>
      expect(vi.mocked(renderDeck)).toHaveBeenLastCalledWith(
        expect.anything(),
        expect.anything(),
        expect.objectContaining({ style: 'minimal' }),
        expect.anything(),
        undefined,
      ),
    );
  });
});

describe('the preview the quick themes update', () => {
  it('is called the deck preview, as its region is, in Chinese and English', async () => {
    const cases = [
      {
        language: 'zh-CN',
        open: '快速换主题',
        help: '此入口只能更新整稿预览。',
        scope: '整稿预览 · 全部 2 页',
        update: '更新整稿预览',
        notice: '已更新整稿预览中 2 页的主题。',
      },
      {
        language: 'en',
        open: 'Quick themes',
        help: 'This entry updates the deck preview.',
        scope: 'Deck preview · All 2 slides',
        update: 'Update deck preview',
        notice: 'Updated the theme for 2 slides in the deck preview.',
      },
    ] as const;
    for (const c of cases) {
      setUiLanguage(c.language);
      const notify = vi.fn();
      const runtime: PresentationRuntime = {
        busy: false,
        demo: false,
        notify,
        run: async (_label, work) => work(new AbortController().signal),
        request: vi.fn(),
        context: { materials: [], includeImages: false },
        modelStamp: 'x',
      };
      const { unmount } = render(
        <ThemeDesigner
          runtime={runtime}
          samples={[{ title: '季度复盘' }, { title: '响应更快' }]}
          onApply={vi.fn()}
        />,
      );
      await userEvent.click(screen.getByRole('button', { name: c.open }));
      expect(screen.getByText(c.help, { exact: false })).toBeInTheDocument();
      expect(screen.getByText(c.scope)).toBeInTheDocument();
      expect(screen.queryByText(/生成预览|[Gg]enerated preview/)).not.toBeInTheDocument();
      await userEvent.click(screen.getByRole('button', { name: c.update }));
      expect(notify).toHaveBeenCalledWith(c.notice);
      unmount();
    }
  });
});
