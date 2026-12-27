import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { planMessages } from '../src/presentation/plan';
import { chooseModel, pickTool } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  localStorage.clear();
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
/** An answer of the assistant that changes nothing. */
const answer = JSON.stringify({ say: '讲得很清楚。', changes: [] });
const answered = () => screen.findByText('讲得很清楚。');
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
    const starters = screen.getByRole('region', { name: '要怎么改这份演示稿？' });
    const buttons = within(starters).getAllByRole('button');
    expect(
      buttons.map((button) => [
        document.getElementById(button.getAttribute('aria-labelledby')!)!.textContent,
        document.getElementById(button.getAttribute('aria-describedby')!)!.textContent,
      ]),
    ).toEqual([
      ['改进整份演示稿', '重点更清楚，版式更好看'],
      ['改进选中的页', '讲清重点，换更合适的版式'],
      ['做一份新的…', '说明主题、听众和页数'],
      ['检查演示稿', '找出问题，先不修改'],
    ]);
    expect(screen.getByRole('heading', { level: 1, name: 'PowerPoint 工作台' })).toHaveClass(
      'sr-only',
    );
    expect(box()).toHaveAttribute('placeholder', '例如：把第 3 页讲得更清楚');
  });

  it('sends a starter as the request it stands for', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(answer);
    renderPpt();
    await user.click(screen.getByRole('button', { name: '检查演示稿' }));
    await answered();
    const words = '检查这份演示稿：哪里不清楚、前后不一致，或有错误？先不要修改。';
    expect(within(screen.getByRole('log')).getByText(words)).toBeInTheDocument();
    expect(JSON.stringify(reply.mock.calls[0][1])).toContain(words);
  });

  it('puts the beginning of a request into the box, to be finished', async () => {
    const user = userEvent.setup();
    renderPpt();
    await user.click(screen.getByRole('button', { name: '做一份新的…' }));
    expect(box()).toHaveValue('做一份 10 页的演示稿，主题是');
    expect(box()).toHaveFocus();
    expect(reply).not.toHaveBeenCalled();
  });

  it('asks before changes, or makes them at once, as chosen beside the box', async () => {
    const user = userEvent.setup();
    renderPpt();
    await user.click(screen.getByRole('button', { name: '修改方式：先问我' }));
    const modes = screen.getAllByRole('menuitemradio');
    expect(modes.map((item) => item.textContent)).toEqual([
      '先问我列出改动，由你点“应用”',
      '自动编辑直接修改，每次都能撤销',
    ]);
    expect(modes[0]).toBeChecked();
    await user.click(modes[1]);
    expect(screen.getByRole('button', { name: '修改方式：自动编辑' })).toBeInTheDocument();
    expect(localStorage.getItem('triobridge.edit-mode.v1')).toBe('auto');
  });

  it('has its tools in "+", each for one request', async () => {
    const user = userEvent.setup();
    renderPpt();
    await openPlus(user);
    expect(screen.queryByRole('menuitemcheckbox')).toBeNull();
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual([
      '参考文件…',
      '粘贴文字',
      '做一份 PPT…',
      '修改选中的页…',
      '重做选中的页',
      '数据图表',
      '更多工具…',
    ]);
    await user.keyboard('{Escape}');
    pickTool('做一份 PPT');
    expect(box()).toHaveAttribute('placeholder', '例如：季度经营汇报，10 页，面向管理层');
    await user.click(screen.getByRole('button', { name: '不用「做一份 PPT」' }));
    expect(box()).toHaveAttribute('placeholder', '例如：把第 3 页讲得更清楚');
    expect(box()).toHaveFocus();
  });

  it('offers Pro only for supporting models and sends it with every request', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue(answer);
    renderPpt(proModels);
    await openPlus(user);
    const item = screen.getByRole('menuitemcheckbox', { name: '使用 GPT-6 Pro 推理' });
    expect(item).toHaveAttribute('aria-checked', 'false');
    expect(item).toHaveAccessibleDescription(
      '适用于复杂的生成和改稿。开启后，模型请求可能耗时更长、使用更多 API 额度。',
    );
    await user.click(item);
    expect(screen.getByText('GPT-6 Pro 推理')).toBeInTheDocument();
    await say('标题讲清楚了吗');
    await answered();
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
    reply.mockResolvedValue(answer);
    renderPpt(proModels);
    await openPlus(user);
    await user.click(screen.getByRole('menuitemcheckbox', { name: '使用 GPT-6 Pro 推理' }));
    await user.click(screen.getByRole('button', { name: '关闭 GPT-6 Pro 推理' }));
    expect(screen.queryByText('GPT-6 Pro 推理')).toBeNull();
    await say('标题讲清楚了吗');
    await answered();
    expect(reply.mock.calls[0][4]).toBe('presentation-deck');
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
    await say('标题讲清楚了吗');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    // The "+" menu is closed while generating, so More tools can't open mid-request.
    expect(screen.getByRole('button', { name: '添加内容' })).toBeDisabled();
    await act(async () => finish(answer));
    await answered();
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
    pickTool('做一份 PPT');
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
    const starters = screen.getByRole('region', { name: 'What should change in this deck?' });
    expect(
      within(starters)
        .getAllByRole('button')
        .map((button) => document.getElementById(button.getAttribute('aria-labelledby')!)!)
        .map((label) => label.textContent),
    ).toEqual([
      'Improve the whole deck',
      'Improve the selected slide',
      'Make a new deck…',
      'Check the deck',
    ]);
    expect(screen.getByRole('textbox', { name: 'Your request' })).toHaveAttribute(
      'placeholder',
      'e.g. make slide 3 clearer',
    );
    await user.click(screen.getByRole('button', { name: 'Changes: Ask first' }));
    expect(screen.getAllByRole('menuitemradio').map((item) => item.textContent)).toEqual([
      'Ask firstLists the changes; you apply them',
      'Auto-editMakes them at once; Undo is on each',
    ]);
    await user.keyboard('{Escape}');
    await user.click(screen.getByRole('button', { name: 'Add content' }));
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual([
      'Reference files…',
      'Paste text',
      'Make a deck…',
      'Change selected slides…',
      'Redesign selected slides',
      'Chart',
      'More tools…',
    ]);
  });

  it('asks to connect a model first', () => {
    const bridge: HostBridge = {
      ...createDemoBridge('powerpoint', vi.fn()),
      mode: 'office',
    };
    renderPpt({ profiles: [], activeId: '' }, bridge);
    expect(screen.getByText('连接你的模型后即可开始。')).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '改进整份演示稿' })).toBeNull();
  });
});
