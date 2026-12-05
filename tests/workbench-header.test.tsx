import { render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge, HostKind } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import type { HeaderSlots } from '../src/shell/header-slots';
import { chooseModel, chooseTask } from './helpers/shell';

afterEach(() => {
  setUiLanguage('zh-CN');
  vi.unstubAllGlobals();
  document.body.innerHTML = '';
});

const office = (host: HostKind): HostBridge => ({
  ...createDemoBridge(host, vi.fn()),
  mode: 'office',
});
const profile = (id: string) => ({ ...emptyProfile(), id, name: id, model: id });

function renderWorkbench(
  bridge: HostBridge,
  options: { profiles?: ProfileState; header?: HeaderSlots | null } = {},
) {
  const props = {
    bridge,
    profiles: options.profiles ?? { profiles: [], activeId: '' },
    onChooseModel: vi.fn(),
    onSettings: vi.fn(),
    onBusyChange: vi.fn(),
  };
  const view = render(<Workbench {...props} header={options.header} />);
  return { ...props, ...view };
}

const taskTrigger = () => screen.getByRole('button', { name: /^任务：/ });
const modelTrigger = () => screen.getByRole('button', { name: /^当前模型：/ });

describe('workbench header', () => {
  it("lists this app's tasks and switches with a fresh result", async () => {
    const user = userEvent.setup();
    renderWorkbench(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '读取示例选区' }));
    await user.click(screen.getByRole('button', { name: '生成预览' }));
    expect(await screen.findByText('固定演示样例 · 未调用 AI')).toBeInTheDocument();
    await user.click(taskTrigger());
    expect(screen.getAllByRole('menuitemradio').map((item) => item.textContent)).toEqual([
      '改写润色',
      '提炼摘要',
      '翻译文本',
      '起草内容',
      '结构化报告',
    ]);
    await user.keyboard('{Escape}');
    await chooseTask(user, '提炼摘要');
    expect(taskTrigger()).toHaveAccessibleName('任务：提炼摘要');
    expect(screen.queryByText('固定演示样例 · 未调用 AI')).not.toBeInTheDocument();
  });

  it('lists PowerPoint workflows and shows text tasks as a segmented control', async () => {
    const user = userEvent.setup();
    renderWorkbench(createDemoBridge('powerpoint', vi.fn()));
    await user.click(taskTrigger());
    expect(screen.getAllByRole('menuitemradio').map((item) => item.textContent)).toEqual([
      '素材生成',
      '编辑现有',
      '数据图表',
      '文案与大纲',
    ]);
    await user.click(screen.getByRole('menuitemradio', { name: '文案与大纲' }));
    const group = screen.getByRole('radiogroup', { name: '文案任务' });
    expect(
      within(group)
        .getAllByRole('radio')
        .map((radio) => radio.textContent),
    ).toEqual(['演示大纲', '改写文案', '整理要点']);
    expect(within(group).getByRole('radio', { name: '演示大纲' })).toHaveAttribute(
      'aria-checked',
      'true',
    );
  });

  it('chooses a model and opens model settings', async () => {
    const user = userEvent.setup();
    const props = renderWorkbench(office('word'), {
      profiles: { profiles: [profile('a'), profile('b')], activeId: 'a' },
    });
    expect(modelTrigger()).toHaveAccessibleName('当前模型：a · a · OpenAI 格式');
    expect(modelTrigger()).toHaveTextContent('a');
    await chooseModel(user, 'b · b · OpenAI 格式');
    expect(props.onChooseModel).toHaveBeenCalledWith('b');
    await user.click(modelTrigger());
    await user.click(screen.getByRole('menuitem', { name: '模型设置…' }));
    expect(props.onSettings).toHaveBeenCalledOnce();
  });

  it('offers model settings when no model exists', async () => {
    const user = userEvent.setup();
    renderWorkbench(office('word'));
    expect(modelTrigger()).toHaveTextContent('添加模型');
    await user.click(modelTrigger());
    expect(screen.queryByRole('menuitemradio')).not.toBeInTheDocument();
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual(['模型设置…']);
  });

  it('header controls are disabled while the workbench is busy', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(() => new Promise<Response>(() => {})),
    );
    const user = userEvent.setup();
    renderWorkbench(createDemoBridge('word', vi.fn()), {
      profiles: { profiles: [profile('pending')], activeId: 'pending' },
    });
    await user.click(screen.getByRole('button', { name: '读取示例选区' }));
    await user.click(screen.getByRole('button', { name: '生成预览' }));
    expect(taskTrigger()).toBeDisabled();
    expect(modelTrigger()).toBeDisabled();
  });

  it('renders through the header slots and not at all while hidden', () => {
    const start = document.body.appendChild(document.createElement('div'));
    const end = document.body.appendChild(document.createElement('div'));
    const { rerender, ...props } = renderWorkbench(createDemoBridge('word', vi.fn()), {
      header: { wide: false, start, end },
    });
    expect(within(start).getByRole('button', { name: /^任务：/ })).toBeInTheDocument();
    expect(within(end).getByRole('button', { name: /^当前模型：/ })).toBeInTheDocument();
    rerender(
      <Workbench
        bridge={props.bridge}
        profiles={props.profiles}
        onChooseModel={props.onChooseModel}
        onSettings={props.onSettings}
        onBusyChange={props.onBusyChange}
        header={null}
      />,
    );
    expect(screen.queryByRole('button', { name: /^任务：/ })).not.toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /^当前模型：/ })).not.toBeInTheDocument();
  });

  it('uses tabs in the wide layout', () => {
    const start = document.body.appendChild(document.createElement('div'));
    const end = document.body.appendChild(document.createElement('div'));
    renderWorkbench(createDemoBridge('word', vi.fn()), { header: { wide: true, start, end } });
    const tabs = within(start).getByRole('tablist', { name: '任务' });
    expect(within(tabs).getAllByRole('tab')).toHaveLength(5);
    expect(within(tabs).getByRole('tab', { name: '改写润色' })).toHaveAttribute(
      'aria-selected',
      'true',
    );
    expect(within(tabs).queryByRole('tab', { name: '生成公式' })).not.toBeInTheDocument();
  });
});
