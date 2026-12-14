import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { createDemoPresentation } from '../src/office/presentation-demo';
import type { PresentationAccess } from '../src/presentation/types';
import { setUiLanguage } from '../src/i18n';
import { templateBytes, type TemplateFixture } from './template-fixture';
import { renderDeck } from '../src/presentation/render';
import { saveTemplateFile } from '../src/presentation/template-store';

// Spy on exports and skip the browser download.
vi.mock('../src/presentation/render', async (original) => {
  const actual = await original<typeof import('../src/presentation/render')>();
  return { ...actual, renderDeck: vi.fn(actual.renderDeck), downloadPresentation: vi.fn() };
});
// jsdom has no IndexedDB: a one-slot store like the real one, which keeps the last save.
const store = vi.hoisted(() => ({ slot: undefined as unknown }));
vi.mock('../src/presentation/template-store', () => ({
  saveTemplateFile: vi.fn(async (value: unknown) => {
    store.slot = value;
    return true;
  }),
  loadTemplateFile: vi.fn(async () => store.slot),
}));

const slides = ['季度复盘', '下一步'].map((title) => ({
  title,
  layout: 'bullets',
  bullets: ['响应更快'],
  notes: '讲稿',
  sources: [],
}));
function setup(access: PresentationAccess = createDemoPresentation(vi.fn())) {
  const notify = vi.fn();
  const runtime: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access,
    busy: false,
    demo: false,
    modelStamp: 'model',
    request: vi.fn().mockResolvedValue(JSON.stringify({ title: '复盘', slides })),
    notify,
    // Like the app, a failed step becomes a notice instead of an exception.
    run: async (_label, work) => {
      try {
        await work(new AbortController().signal);
      } catch (error) {
        notify((error as Error).message);
      }
    },
  };
  const view = render(<DeckGenerator {...runtime} />);
  return { notify, view };
}
// The deck settings sit in the toolbar's 模板, 样式 and 尺寸 panels, one open at a time.
const TEMPLATE = /^(模板|Template)$/;
const STYLE = /^(样式|Style)$/;
const SIZE = /^(尺寸|Size)$/;
async function open(name: RegExp) {
  const toggle = screen.getByRole('button', { name });
  if (toggle.getAttribute('aria-expanded') !== 'true') await userEvent.click(toggle);
}
const template = async (name = '公司模板.potx', options?: TemplateFixture) =>
  new File([await templateBytes(options)], name);
const input = () =>
  screen.getByLabelText(/选择模板文件|Choose a template file/) as HTMLInputElement;
async function choose(file: File) {
  await open(TEMPLATE);
  fireEvent.change(input(), { target: { files: [file] } });
}
async function generate() {
  fireEvent.change(screen.getByRole('textbox', { name: /演示要求|Presentation brief/ }), {
    target: { value: '复盘' },
  });
  fireEvent.change(screen.getByLabelText(/生成页数|Number of slides/), { target: { value: '2' } });
  await userEvent.click(screen.getByRole('button', { name: /生成整套 PPT|Generate deck/ }));
  return within(await screen.findByRole('region', { name: /整稿预览|Deck preview/ }));
}

beforeEach(() => {
  localStorage.clear();
  store.slot = undefined;
});
afterEach(() => setUiLanguage('zh-CN'));

describe('template themes in the deck generator', () => {
  it("applies a template file's colours and fonts to the deck", async () => {
    setup();
    await choose(await template());
    expect(await screen.findByText('正在使用模板：公司模板（16:9）')).toBeInTheDocument();
    expect(input().value).toBe('');
    await open(STYLE);
    expect(screen.getByLabelText('字体')).toHaveValue('Source Sans 3');
    const preview = await generate();
    const stage = preview.getByRole('figure', { name: '第 1 页预览' });
    expect(stage.innerHTML).toContain('思源黑体');
    expect(stage.innerHTML).toMatch(/rgb\(200, 16, 46\)|#C8102E/i);
  });

  it('restores the default theme and size', async () => {
    setup();
    await choose(await template('宽屏.potx', { size: { cx: 9144000, cy: 5715000 } }));
    await screen.findByText(/正在使用模板：宽屏/);
    await userEvent.click(screen.getByRole('button', { name: '改回默认主题' }));
    expect(screen.queryByText(/正在使用模板/)).not.toBeInTheDocument();
    await open(STYLE);
    expect(screen.getByLabelText('字体')).toHaveValue('Aptos');
    await open(SIZE);
    expect(screen.getByLabelText('页面比例')).toHaveValue('wide');
    expect(screen.queryByRole('option', { name: /模板尺寸/ })).not.toBeInTheDocument();
  });

  it('offers the last template again after a reload', async () => {
    const { view } = setup();
    await choose(await template());
    await screen.findByText(/正在使用模板/);
    view.unmount();
    setup();
    await open(TEMPLATE);
    await userEvent.click(screen.getByRole('button', { name: '使用上次的模板：公司模板' }));
    expect(screen.getByText('正在使用模板：公司模板（16:9）')).toBeInTheDocument();
    await open(STYLE);
    expect(screen.getByLabelText('字体')).toHaveValue('Source Sans 3');
  });

  it('adds the template size when it is not 16:9 or 4:3', async () => {
    setup();
    await choose(await template('宽屏.potx', { size: { cx: 9144000, cy: 5715000 } }));
    expect(await screen.findByText('正在使用模板：宽屏（10 × 6.25 英寸）')).toBeInTheDocument();
    await open(SIZE);
    expect(screen.getByLabelText('页面比例')).toHaveValue('template');
    expect(screen.getByRole('option', { name: '模板尺寸（10 × 6.25 英寸）' })).toBeInTheDocument();
    const preview = await generate();
    expect(preview.getByRole('figure', { name: '第 1 页预览' }).style.aspectRatio).toBe(
      '720 / 450',
    );
  });

  it('leaves everything unchanged for a file that is not a presentation', async () => {
    const { notify } = setup();
    await choose(new File(['hello'], 'notes.pptx'));
    await vi.waitFor(() =>
      expect(notify).toHaveBeenCalledWith(expect.stringMatching('不是 PowerPoint 演示稿或模板')),
    );
    expect(screen.queryByText(/正在使用模板/)).not.toBeInTheDocument();
    await open(STYLE);
    expect(screen.getByLabelText('字体')).toHaveValue('Aptos');
  });

  it('reads the open presentation when PowerPoint can export it', async () => {
    const demo = createDemoPresentation(vi.fn());
    const bytes = await templateBytes();
    setup({
      ...demo,
      capabilities: { ...demo.capabilities, backup: true },
      backup: async () => new Blob([bytes]),
    });
    await open(TEMPLATE);
    await userEvent.click(screen.getByRole('button', { name: '使用当前演示稿' }));
    expect(await screen.findByText('正在使用模板：当前演示稿（16:9）')).toBeInTheDocument();
  });

  it('explains a failed read of the open presentation in the UI language', async () => {
    for (const language of ['zh-CN', 'en'] as const) {
      setUiLanguage(language);
      const demo = createDemoPresentation(vi.fn());
      const { notify, view } = setup({
        ...demo,
        capabilities: { ...demo.capabilities, backup: true },
        backup: () => Promise.reject(new Error('当前 Office 无法导出原稿，请使用“另存为”备份。')),
      });
      await open(TEMPLATE);
      await userEvent.click(
        screen.getByRole('button', { name: /使用当前演示稿|Use the open presentation/ }),
      );
      await vi.waitFor(() =>
        expect(notify).toHaveBeenCalledWith(
          language === 'en'
            ? expect.stringContaining('Couldn’t read the open presentation')
            : expect.stringContaining('无法读取当前演示稿'),
        ),
      );
      expect(notify).not.toHaveBeenCalledWith(expect.stringContaining('备份'));
      expect(screen.queryByText(/正在使用模板|Using template/)).not.toBeInTheDocument();
      await open(STYLE);
      expect(screen.getByLabelText(/^字体$|^Font$/)).toHaveValue('Aptos');
      view.unmount();
    }
  });

  it('drops the template label when the theme designer applies another theme', async () => {
    setup();
    await choose(await template());
    await screen.findByText(/正在使用模板/);
    await generate();
    await userEvent.click(screen.getByRole('button', { name: '快速换主题' }));
    await userEvent.click(screen.getByRole('radio', { name: /夜间讲堂/ }));
    await userEvent.click(screen.getByRole('button', { name: '更新生成预览' }));
    await open(TEMPLATE);
    expect(screen.queryByText(/正在使用模板/)).not.toBeInTheDocument();
  });

  it('hides the open-presentation choice when PowerPoint cannot export it', async () => {
    setup();
    await open(TEMPLATE);
    expect(screen.getByRole('button', { name: '使用模板文件…' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '使用当前演示稿' })).not.toBeInTheDocument();
  });

  it("includes a template's logos and backgrounds by default and locks the page size", async () => {
    setup();
    await choose(await template('公司模板.potx', { art: true }));
    expect(await screen.findByRole('checkbox', { name: /带入徽标和背景/ })).toBeChecked();
    await open(SIZE);
    expect(screen.getByLabelText('页面比例')).toBeDisabled();
    expect(screen.getByText('使用模板版式时页面尺寸与模板一致。')).toBeInTheDocument();
    const preview = await generate();
    const figure = preview.getByRole('figure', { name: '第 1 页预览' });
    expect(figure.querySelector('.slide-canvas-art img')).not.toBeNull();
    await userEvent.click(preview.getByRole('button', { name: '下载完整 PPT' }));
    await vi.waitFor(() =>
      expect(vi.mocked(renderDeck)).toHaveBeenLastCalledWith(
        expect.anything(),
        expect.anything(),
        expect.objectContaining({ frame: expect.anything() }),
        { width: 960, height: 540 },
        expect.objectContaining({ layouts: expect.anything() }),
      ),
    );
    await open(TEMPLATE);
    await userEvent.click(screen.getByRole('checkbox', { name: /带入徽标和背景/ }));
    expect(figure.querySelector('.slide-canvas-art')).toBeNull();
    await open(SIZE);
    expect(screen.getByLabelText('页面比例')).not.toBeDisabled();
  });

  it("leaves the deck background to the template's layouts while they are used", async () => {
    setup();
    await choose(await template('公司模板.potx', { art: true }));
    await screen.findByRole('checkbox', { name: /带入徽标和背景/ });
    await open(STYLE);
    const background = screen.getByRole('group', { name: '整稿默认背景' });
    expect(background).toBeDisabled();
    expect(
      within(background).getByText(
        '使用模板版式时，背景来自模板；可在「本页背景」中为单页另选背景。',
      ),
    ).toBeInTheDocument();
    await open(TEMPLATE);
    await userEvent.click(screen.getByRole('checkbox', { name: /带入徽标和背景/ }));
    await open(STYLE);
    expect(screen.getByRole('group', { name: '整稿默认背景' })).not.toBeDisabled();
  });

  it('says how to insert into an open deck whose slide size differs from the template', async () => {
    const access = createDemoPresentation(vi.fn());
    const { notify } = setup({
      ...access,
      prepareInsert: vi
        .fn()
        .mockResolvedValue({ slideIds: ['a'], size: { width: 720, height: 540 } }),
    });
    await choose(await template('公司模板.potx', { art: true }));
    await screen.findByRole('checkbox', { name: /带入徽标和背景/ });
    await generate();
    await userEvent.click(screen.getByRole('button', { name: '更多使用方式' }));
    await userEvent.click(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' }));
    await userEvent.click(screen.getByRole('button', { name: '确认插入 2 页' }));
    await vi.waitFor(() =>
      expect(notify).toHaveBeenCalledWith(
        '当前演示稿的页面尺寸与模板不同。要插入，请取消勾选「带入徽标和背景」；也可以下载整稿。',
      ),
    );
  });

  it('brings back the last template with its logos and backgrounds after a reload', async () => {
    const { view } = setup();
    await choose(await template('公司模板.potx', { art: true }));
    await screen.findByRole('checkbox', { name: /带入徽标和背景/ });
    view.unmount();
    setup();
    await open(TEMPLATE);
    await userEvent.click(screen.getByRole('button', { name: '使用上次的模板：公司模板' }));
    expect(await screen.findByRole('checkbox', { name: /带入徽标和背景/ })).toBeChecked();
  });

  it("never brings back another template's logos when the last one's were not stored", async () => {
    const { view } = setup();
    await choose(await template('品牌甲.potx', { art: true }));
    await screen.findByText(/正在使用模板：品牌甲/);
    // The second template's art fails to store, so the store still holds the first one's.
    vi.mocked(saveTemplateFile).mockResolvedValueOnce(false);
    await choose(await template('品牌乙.potx', { art: true }));
    await screen.findByText(/正在使用模板：品牌乙/);
    view.unmount();
    const { notify } = setup();
    await open(TEMPLATE);
    await userEvent.click(screen.getByRole('button', { name: '使用上次的模板：品牌乙' }));
    await screen.findByText(/正在使用模板：品牌乙/);
    expect(notify).toHaveBeenCalledWith(
      '已恢复模板的颜色和字体。要带入徽标和背景，请重新选择模板文件。',
    );
    expect(screen.queryByRole('checkbox', { name: /带入徽标和背景/ })).not.toBeInTheDocument();
  });

  it('offers no art switch for a template without art', async () => {
    setup();
    await choose(await template());
    await screen.findByText(/正在使用模板/);
    expect(screen.queryByRole('checkbox', { name: /带入徽标和背景/ })).not.toBeInTheDocument();
  });

  it('speaks English', async () => {
    setUiLanguage('en');
    setup();
    await open(TEMPLATE);
    expect(screen.getByRole('button', { name: 'Use a template file…' })).toBeInTheDocument();
    await choose(await template());
    expect(await screen.findByText('Using template: 公司模板 (16:9)')).toBeInTheDocument();
    expect(screen.getByRole('button', { name: 'Restore default theme' })).toBeInTheDocument();
  });
});
