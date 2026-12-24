import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { DEMO_SOURCES, createDemoBridge } from '../src/office/demo';
import { planMessages } from '../src/presentation/plan';
import { chooseModel } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };
const astra = {
  ...emptyProfile(),
  id: 'astra',
  name: 'Astra',
  model: 'gpt-6.2-astra',
  baseUrl: 'https://api.openai.com/v1',
};
const sol = { ...astra, id: 'sol', name: 'Sol', model: 'gpt-6.2-sol' };
const proModels: ProfileState = { profiles: [astra, sol], activeId: astra.id };

function renderPpt(profiles: ProfileState = withModel, bridge?: HostBridge) {
  const onWrite = vi.fn();
  const used = bridge ?? createDemoBridge('powerpoint', onWrite);
  const onBusyChange = vi.fn();
  render(
    <Assistant
      bridge={used}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={onBusyChange}
    />,
  );
  return { bridge: used, onWrite, onBusyChange };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
async function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const outline = (count: number) =>
  JSON.stringify({
    slides: Array.from({ length: count }, (_, i) => ({
      title: `第 ${i + 1} 页标题`,
      bullets: ['要点一', '要点二'],
    })),
  });
async function openPlus(user: ReturnType<typeof userEvent.setup>) {
  await user.click(screen.getByRole('button', { name: '添加内容' }));
}
async function openMoreTools(user: ReturnType<typeof userEvent.setup>) {
  await openPlus(user);
  await user.click(screen.getByRole('menuitem', { name: '更多工具…' }));
}
const moreTools = () => screen.getByRole('region', { name: '更多工具' });

describe('the PowerPoint box', () => {
  it('shows the PowerPoint starters and placeholder', () => {
    renderPpt();
    const starters = screen.getByRole('region', {
      name: '选中幻灯片，或直接说要做什么',
    });
    const buttons = within(starters).getAllByRole('button');
    expect(buttons).toHaveLength(4);
    expect(
      within(starters).getByRole('button', { name: '做一份 PPT…' }),
    ).toHaveAccessibleDescription('先看规划，再生成整套');
    expect(
      within(starters).getByRole('button', { name: '修改选中的页' }),
    ).toHaveAccessibleDescription('改整页，或只改选中的对象');
    expect(
      within(starters).getByRole('button', { name: '重做选中的页' }),
    ).toHaveAccessibleDescription('换成新版式，原页保留');
    expect(buttons[3]).toHaveAccessibleName('对话…');
    expect(screen.getByRole('heading', { level: 1, name: 'PowerPoint 工作台' })).toHaveClass(
      'sr-only',
    );
    expect(box()).toHaveAttribute('placeholder', '例如：季度经营汇报，10 页');
    expect(screen.queryByRole('button', { name: /PPT 工作模式/ })).toBeNull();
  });

  it('pins the deck action from its starter and focuses the box', async () => {
    const user = userEvent.setup();
    renderPpt();
    await user.click(screen.getByRole('button', { name: '做一份 PPT…' }));
    expect(screen.getByRole('button', { name: '操作：做一份 PPT' })).toBeInTheDocument();
    expect(box()).toHaveFocus();
    await user.click(screen.getByRole('button', { name: '修改选中的页' }));
    expect(screen.getByRole('button', { name: '操作：修改选中的页' })).toBeInTheDocument();
    expect(box()).toHaveFocus();
  });

  it('lists the PowerPoint actions in the pill', async () => {
    const user = userEvent.setup();
    renderPpt();
    await user.click(screen.getByRole('button', { name: '操作：自动' }));
    expect(screen.getAllByRole('menuitemradio').map((item) => item.textContent)).toEqual([
      '自动',
      '做一份 PPT',
      '修改选中的页',
      '重做选中的页',
      '演示大纲',
      '改写文案',
      '整理要点',
      '提问',
      '对话',
      '数据图表',
    ]);
  });

  it('writes an outline as slides, without reading the selection', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(outline(5));
    const bridge = createDemoBridge('powerpoint', vi.fn());
    const read = vi.spyOn(bridge, 'readSelection');
    renderPpt(withModel, bridge);
    const written = vi.fn();
    vi.spyOn(bridge, 'prepareWrite').mockImplementation(async (kind) => ({
      label: kind,
      before: '',
      commit: async (text) => written(kind, text),
    }));
    await say('写一个 5 页提纲');
    const card = await screen.findByRole('region', { name: '大纲' });
    expect(within(card).getByText('5 页 · 10 条要点')).toBeInTheDocument();
    // The slides read as slides, not as JSON.
    expect(within(card).getByRole('heading', { name: '第 5 页标题' })).toBeInTheDocument();
    expect(read).not.toHaveBeenCalled();
    const sent = JSON.parse(String(reply.mock.calls[0][1][1].content));
    expect(sent.task).toBe('演示大纲');
    expect(sent.documentContent).toBe('');
    await user.click(within(card).getByRole('button', { name: '创建幻灯片' }));
    await waitFor(() => expect(written).toHaveBeenCalledTimes(1));
    expect(written.mock.calls[0][0]).toBe('slides');
    expect(JSON.parse(written.mock.calls[0][1]).slides).toHaveLength(5);
    expect(within(card).getByText('已在末尾添加 5 页')).toBeInTheDocument();
  });

  it('writes the demo outline into the demo presentation', async () => {
    const user = userEvent.setup();
    const onWrite = vi.fn();
    renderPpt({ profiles: [], activeId: '' }, createDemoBridge('powerpoint', onWrite));
    await say('写一个演示大纲');
    const card = await screen.findByRole('region', { name: '大纲' });
    await user.click(within(card).getByRole('button', { name: '创建幻灯片' }));
    await waitFor(() => expect(onWrite).toHaveBeenCalledTimes(1));
    expect(onWrite.mock.calls[0][0]).toContain('"slides"');
  });

  it('rewrites the selected slide text', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('更短的文案');
    const onWrite = vi.fn();
    renderPpt(withModel, createDemoBridge('powerpoint', onWrite));
    await user.click(screen.getByRole('button', { name: '操作：自动' }));
    await user.click(screen.getByRole('menuitemradio', { name: '改写文案' }));
    await say('更短');
    const log = await screen.findByRole('log', { name: '对话记录' });
    expect(
      within(log).getByRole('button', {
        name: `选区 · ${DEMO_SOURCES.powerpoint.length.toLocaleString()} 字`,
      }),
    ).toBeInTheDocument();
    const card = await screen.findByRole('region', { name: '草稿' });
    // A slide's rewrite reads as tracked changes too.
    expect(within(card).getByRole('radiogroup', { name: '视图' })).toBeInTheDocument();
    const sent = JSON.parse(String(reply.mock.calls[0][1][1].content));
    expect(sent.task).toBe('改写文案');
    expect(sent.documentContent).toBe(DEMO_SOURCES.powerpoint);
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(onWrite).toHaveBeenCalledWith('更短的文案'));
  });

  it('offers Pro only for supporting models and sends it with every request', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue(outline(3));
    renderPpt(proModels);
    await openPlus(user);
    const item = screen.getByRole('menuitemcheckbox', { name: '使用 GPT-6 Pro 推理' });
    expect(item).toHaveAttribute('aria-checked', 'false');
    expect(item).toHaveAccessibleDescription(
      '适用于复杂的生成和改稿。开启后，模型请求可能耗时更长、使用更多 API 额度。',
    );
    await user.click(item);
    expect(screen.getByText('GPT-6 Pro 推理')).toBeInTheDocument();
    await say('写一个 3 页提纲');
    await screen.findByRole('region', { name: '大纲' });
    expect(reply.mock.calls[0][4]).toBe('presentation-pro');
    // Another model starts without Pro.
    await chooseModel(user, /^Sol · gpt-6\.2-sol/);
    expect(screen.queryByText('GPT-6 Pro 推理')).toBeNull();
    await openPlus(user);
    expect(screen.getByRole('menuitemcheckbox', { name: '使用 GPT-6 Pro 推理' })).toHaveAttribute(
      'aria-checked',
      'false',
    );
    await user.keyboard('{Escape}');
    // Switching back doesn't bring it back either.
    await chooseModel(user, /^Astra · gpt-6\.2-astra/);
    expect(screen.queryByText('GPT-6 Pro 推理')).toBeNull();
  });

  it('turns Pro off from its chip, and sends without it', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue(outline(3));
    renderPpt(proModels);
    await openPlus(user);
    await user.click(screen.getByRole('menuitemcheckbox', { name: '使用 GPT-6 Pro 推理' }));
    await user.click(screen.getByRole('button', { name: '关闭 GPT-6 Pro 推理' }));
    expect(screen.queryByText('GPT-6 Pro 推理')).toBeNull();
    await say('写一个 3 页提纲');
    await screen.findByRole('region', { name: '大纲' });
    expect(reply.mock.calls[0][4]).toBeUndefined();
  });

  it('offers no Pro item for other models', async () => {
    const user = userEvent.setup();
    renderPpt();
    await openPlus(user);
    expect(screen.queryByRole('menuitemcheckbox')).toBeNull();
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual([
      '参考文件…',
      '粘贴文字',
      '更多工具…',
    ]);
  });

  it('More tools holds slide tools, the working copy and the chart builder', async () => {
    const user = userEvent.setup();
    renderPpt();
    await openMoreTools(user);
    const tools = moreTools();
    const pages = within(tools).getByRole('radiogroup', { name: '工具' });
    expect(
      within(pages)
        .getAllByRole('radio')
        .map((item) => item.textContent),
    ).toEqual(['页面工具', '工作副本', '图表工具']);
    // 页面工具 works on the open presentation; copies open on their own page.
    expect(within(tools).getByRole('radio', { name: '页面工具' })).toBeChecked();
    expect(within(tools).getByRole('button', { name: '读取页面与对象' })).toBeInTheDocument();
    expect(within(tools).getByLabelText('打开 PPTX 工作副本')).not.toBeVisible();
    await user.click(within(tools).getByRole('radio', { name: '工作副本' }));
    expect(within(tools).getByLabelText('打开 PPTX 工作副本')).toBeVisible();
    // With no copy open, there is nothing to read yet.
    expect(within(tools).queryByRole('button', { name: '读取页面与对象' })).toBeNull();
    await user.click(within(tools).getByRole('radio', { name: '图表工具' }));
    expect(within(tools).getByRole('textbox', { name: '含表头的数据' })).toBeInTheDocument();
  });

  it('opens More tools and comes back with its state kept', async () => {
    const user = userEvent.setup();
    renderPpt();
    await openMoreTools(user);
    const tools = moreTools();
    await user.click(within(tools).getByRole('radio', { name: '图表工具' }));
    // The box and the thread give way while More tools is open.
    expect(screen.queryByRole('textbox', { name: '输入要求' })).toBeNull();
    fireEvent.change(within(tools).getByRole('textbox', { name: '含表头的数据' }), {
      target: { value: 'Month,Sales\nJan,120' },
    });
    await user.click(within(tools).getByRole('button', { name: '返回对话' }));
    expect(screen.queryByRole('region', { name: '更多工具' })).toBeNull();
    await waitFor(() => expect(box()).toHaveFocus());
    await openMoreTools(user);
    expect(within(moreTools()).getByRole('radio', { name: '图表工具' })).toBeChecked();
    expect(within(moreTools()).getByRole('textbox', { name: '含表头的数据' })).toHaveValue(
      'Month,Sales\nJan,120',
    );
  });

  it('disables More tools while a request runs, and back while a tool runs', async () => {
    const user = userEvent.setup();
    let finish: (value: string) => void = () => {};
    reply.mockImplementationOnce(
      () =>
        new Promise<string>((resolve) => {
          finish = resolve;
        }),
    );
    const { onBusyChange } = renderPpt();
    await say('写一个 3 页提纲');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    // The "+" menu is closed while generating, so More tools can't open mid-request.
    expect(screen.getByRole('button', { name: '添加内容' })).toBeDisabled();
    await act(async () => finish(outline(3)));
    await screen.findByRole('region', { name: '大纲' });
    // A More tools operation holds back.
    let release: (value: string) => void = () => {};
    reply.mockImplementationOnce(
      () =>
        new Promise<string>((resolve) => {
          release = resolve;
        }),
    );
    await openMoreTools(user);
    const tools = moreTools();
    await user.click(within(tools).getByRole('radio', { name: '图表工具' }));
    fireEvent.change(within(tools).getByRole('textbox', { name: '含表头的数据' }), {
      target: { value: 'Month,Sales\nJan,120\nFeb,150' },
    });
    await user.click(within(tools).getByRole('button', { name: '让模型推荐图表' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(within(tools).getByRole('button', { name: '返回对话' })).toBeDisabled();
    expect(onBusyChange).toHaveBeenLastCalledWith(true);
    await act(async () => release('not json'));
    await waitFor(() =>
      expect(within(tools).getByRole('button', { name: '返回对话' })).toBeEnabled(),
    );
    expect(onBusyChange).toHaveBeenLastCalledWith(false);
  });

  it('plans a deck in the thread, reading nothing from the presentation', async () => {
    reply.mockReturnValueOnce(new Promise(() => {}));
    const bridge = createDemoBridge('powerpoint', vi.fn());
    const read = vi.spyOn(bridge, 'readSelection');
    const slides = vi.spyOn(bridge.presentation!, 'read');
    renderPpt(withModel, bridge);
    await say('做一份 PPT 介绍新产品，12 页');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(reply.mock.calls[0][1]).toEqual(
      planMessages({ materials: [], includeImages: false }, '做一份 PPT 介绍新产品，12 页', 12),
    );
    expect(screen.getByRole('region', { name: '页面规划' })).toBeInTheDocument();
    expect(screen.queryByRole('region', { name: '更多工具' })).toBeNull();
    expect(read).not.toHaveBeenCalled();
    expect(slides).not.toHaveBeenCalled();
  });

  it('speaks English in PowerPoint', async () => {
    const user = userEvent.setup();
    act(() => setUiLanguage('en'));
    renderPpt();
    const starters = screen.getByRole('region', {
      name: 'Select slides, or say what to make',
    });
    expect(within(starters).getByRole('button', { name: 'Make a deck…' })).toBeInTheDocument();
    expect(
      within(starters).getByRole('button', { name: 'Change selected slides' }),
    ).toBeInTheDocument();
    expect(within(starters).getByRole('button', { name: 'Chat…' })).toHaveAccessibleDescription(
      "Doesn't read the document",
    );
    expect(screen.getByRole('textbox', { name: 'Your request' })).toHaveAttribute(
      'placeholder',
      'e.g. a 10-slide review',
    );
    await user.click(screen.getByRole('button', { name: 'Action: Auto' }));
    expect(screen.getAllByRole('menuitemradio').map((item) => item.textContent)).toEqual([
      'Auto',
      'Make a deck',
      'Change selected slides',
      'Redesign selected slides',
      'Presentation outline',
      'Rewrite slide text',
      'Organize key points',
      'Ask',
      'Chat',
      'Chart',
    ]);
  });

  it('asks to connect a model first', () => {
    const bridge: HostBridge = {
      ...createDemoBridge('powerpoint', vi.fn()),
      mode: 'office',
    };
    renderPpt({ profiles: [], activeId: '' }, bridge);
    expect(screen.getByText('连接你的模型后即可开始。')).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '做一份 PPT…' })).toBeNull();
  });
});
