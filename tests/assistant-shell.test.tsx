import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import { Assistant } from '../src/components/assistant/Assistant';
import { Composer } from '../src/components/assistant/Composer';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { createDemoBridge } from '../src/office/demo';
import { chooseModel, openOverflow, openPage } from './helpers/shell';
import { olderExcel } from './helpers/excel';

function renderAssistant(
  bridge: HostBridge,
  profiles: ProfileState = { profiles: [], activeId: '' },
) {
  const onSettings = vi.fn();
  render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={onSettings}
      onBusyChange={vi.fn()}
    />,
  );
  return { onSettings };
}

const officeBridge = (host: 'word' | 'excel'): HostBridge => ({
  host,
  mode: 'office',
  capabilities: {
    read: true,
    replace: host === 'word',
    insert: host === 'word',
    formula: host === 'excel',
    slides: false,
  },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
});

describe('the assistant shell', () => {
  it('renders starters per host', () => {
    renderAssistant(createDemoBridge('word', vi.fn()));
    for (const name of ['改写润色', '提炼摘要', '翻译成英文', '起草内容…', '写报告…', '对话…'])
      expect(screen.getByRole('button', { name })).toBeInTheDocument();
    // Each starter is described by its task's description.
    expect(screen.getByRole('button', { name: '改写润色' })).toHaveAccessibleDescription(
      '更清晰，保留原意',
    );
  });

  it('renders the Excel starters', () => {
    renderAssistant(olderExcel());
    for (const name of ['写公式…', '解释公式', '分析数据', '新建表格…', '对话…'])
      expect(screen.getByRole('button', { name })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '改写润色' })).not.toBeInTheDocument();
  });

  it('names the action button and keeps the sr-only heading', () => {
    renderAssistant(createDemoBridge('word', vi.fn()));
    expect(screen.getByRole('button', { name: '操作：自动' })).toBeInTheDocument();
    expect(screen.getByRole('heading', { level: 1, name: 'Word 工作台' })).toHaveClass('sr-only');
    expect(screen.getByRole('textbox', { name: '输入要求' })).toHaveAttribute(
      'placeholder',
      '例如：更正式一些',
    );
  });

  it('a starter that needs words pins its task and focuses the box', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '起草内容…' }));
    expect(screen.getByRole('button', { name: '操作：起草内容' })).toBeInTheDocument();
    const box = screen.getByRole('textbox', { name: '输入要求' });
    expect(box).toHaveFocus();
    expect(box).toHaveAttribute(
      'placeholder',
      '例如：写一封项目进度邮件，包含已完成事项和下周计划',
    );
  });

  it('the action menu lists Auto and every task, with Word Ask', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '操作：自动' }));
    const items = screen.getAllByRole('menuitemradio').map((item) => item.textContent);
    expect(items).toEqual([
      '自动',
      '改写润色',
      '提炼摘要',
      '翻译',
      '起草内容',
      '写报告',
      '提问',
      '对话',
    ]);
    await user.click(screen.getByRole('menuitemradio', { name: '提问' }));
    expect(screen.getByRole('button', { name: '操作：提问' })).toBeInTheDocument();
  });

  it('shows the connect card without a model', async () => {
    const user = userEvent.setup();
    const bridge = officeBridge('word');
    const { onSettings } = renderAssistant(bridge);
    expect(screen.getByText('连接你的模型后即可开始。')).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '改写润色' })).not.toBeInTheDocument();
    expect(screen.getByRole('textbox', { name: '输入要求' })).toBeDisabled();
    await user.click(screen.getByRole('button', { name: '添加模型' }));
    expect(onSettings).toHaveBeenCalledTimes(1);
    expect(bridge.readSelection).not.toHaveBeenCalled();
    // Inside Office, no model means no demo model either.
    expect(screen.queryByText('演示模型 · 无需 API Key')).not.toBeInTheDocument();
  });

  it('keeps a newer shared activation when an earlier choice finishes', async () => {
    const { parseSharedState } = await import('../src/core/shared-model-client');
    const shared = parseSharedState({
      version: 2,
      revision: 1,
      activeId: 'a',
      storage: 'macos-keychain',
      profiles: ['a', 'b', 'c'].map((id) => ({
        id,
        name: id,
        baseUrl: 'https://example.com/v1',
        model: id,
        timeoutSeconds: 60,
        hasKey: true,
        revision: 1,
      })),
    });
    let finish!: () => void;
    const onChooseModel = vi.fn(
      () =>
        new Promise<void>((resolve) => {
          finish = resolve;
        }),
    );
    const props = {
      bridge: createDemoBridge('word', vi.fn()),
      onChooseModel,
      onSettings: vi.fn(),
      onBusyChange: vi.fn(),
      profiles: {
        ...shared,
        mode: 'shared' as const,
        connection: 'ready' as const,
        legacyAvailable: false,
      },
    };
    const { rerender } = render(<Assistant {...props} />);
    await chooseModel(userEvent, /^b · b/);
    rerender(<Assistant {...props} profiles={{ ...props.profiles, activeId: 'c', revision: 3 }} />);
    expect(screen.getByRole('button', { name: /^当前模型：c · c/ })).toBeInTheDocument();
    await act(async () => finish());
    expect(screen.getByRole('button', { name: /^当前模型：c · c/ })).toBeInTheDocument();
  });

  it('shows the shared settings state on the same card', () => {
    renderAssistant(officeBridge('excel'), { profiles: [], activeId: '', mode: 'checking' });
    expect(screen.getByText('正在读取共享模型设置…')).toBeInTheDocument();
    expect(screen.getByRole('textbox', { name: '输入要求' })).toBeDisabled();
  });

  it('keeps the demo note and the sample picker', () => {
    render(
      <Assistant
        bridge={createDemoBridge('word', vi.fn())}
        profiles={{ profiles: [], activeId: '' }}
        onChooseModel={vi.fn()}
        onSettings={vi.fn()}
        onBusyChange={vi.fn()}
        demoScenario="basic"
        onDemoScenarioChange={vi.fn()}
      />,
    );
    expect(screen.getByText(/演示模式：使用示例内容和固定结果/)).toBeInTheDocument();
    expect(screen.getByLabelText('示例文档')).toHaveValue('basic');
  });
});

describe('the model menu in the header', () => {
  afterEach(() => vi.unstubAllGlobals());
  const office = (): HostBridge => ({ ...createDemoBridge('word', vi.fn()), mode: 'office' });
  const profile = (id: string) => ({ ...emptyProfile(), id, name: id, model: id });
  const modelTrigger = () => screen.getByRole('button', { name: /^当前模型：/ });
  function renderWith(profiles: ProfileState, bridge = office()) {
    const props = {
      bridge,
      profiles,
      onChooseModel: vi.fn(),
      onSettings: vi.fn(),
      onBusyChange: vi.fn(),
    };
    return { ...props, ...render(<Assistant {...props} />) };
  }

  it('chooses a model and opens model settings', async () => {
    const user = userEvent.setup();
    // A model on a known service needs no format beside its name, whatever model it is.
    const other = { ...profile('b'), baseUrl: 'https://example.test/v1' };
    const props = renderWith({ profiles: [profile('a'), other], activeId: 'a' });
    expect(modelTrigger()).toHaveAccessibleName('当前模型：a · a');
    await chooseModel(user, 'b · b · OpenAI 格式');
    expect(props.onChooseModel).toHaveBeenCalledWith('b');
    await user.click(modelTrigger());
    await user.click(screen.getByRole('menuitem', { name: '模型设置…' }));
    expect(props.onSettings).toHaveBeenCalledOnce();
  });

  it('offers only model settings when no model exists', async () => {
    const user = userEvent.setup();
    renderWith({ profiles: [], activeId: '' });
    expect(modelTrigger()).toHaveTextContent('添加模型');
    await user.click(modelTrigger());
    expect(screen.queryByRole('menuitemradio')).not.toBeInTheDocument();
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual(['模型设置…']);
  });

  it('is disabled while a request runs', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(() => new Promise<Response>(() => {})),
    );
    const user = userEvent.setup();
    renderWith(
      { profiles: [profile('pending')], activeId: 'pending' },
      createDemoBridge('word', vi.fn()),
    );
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    await screen.findByRole('button', { name: '停止' });
    expect(modelTrigger()).toBeDisabled();
  });

  it('renders through the header slots, and not at all while hidden', () => {
    const start = document.body.appendChild(document.createElement('div'));
    const end = document.body.appendChild(document.createElement('div'));
    const props = {
      bridge: createDemoBridge('word', vi.fn()),
      profiles: { profiles: [], activeId: '' },
      onChooseModel: vi.fn(),
      onSettings: vi.fn(),
      onBusyChange: vi.fn(),
    };
    const { rerender } = render(<Assistant {...props} header={{ wide: false, start, end }} />);
    expect(within(start).getByText('三桥 AI')).toBeInTheDocument();
    expect(within(end).getByRole('button', { name: /^当前模型：/ })).toBeInTheDocument();
    rerender(<Assistant {...props} header={null} />);
    expect(screen.queryByRole('button', { name: /^当前模型：/ })).not.toBeInTheDocument();
    start.remove();
    end.remove();
  });
});

describe('the composer', () => {
  function renderComposer(value: string) {
    const onSend = vi.fn();
    render(
      <Composer
        value={value}
        onChange={vi.fn()}
        action={{ id: 'auto', label: '自动' }}
        actions={[{ id: 'auto', label: '自动' }]}
        onAction={vi.fn()}
        onSend={onSend}
        onStop={vi.fn()}
        generating={false}
        disabled={false}
        canSend
        placeholder=""
        plusEntries={[]}
        inputRef={{ current: null }}
      />,
    );
    return { onSend, box: screen.getByRole('textbox', { name: '输入要求' }) };
  }

  it('sends on Enter and on the Send button, and not on Shift+Enter', async () => {
    const { onSend, box } = renderComposer('更正式一些');
    fireEvent.keyDown(box, { key: 'Enter', shiftKey: true });
    expect(onSend).not.toHaveBeenCalled();
    fireEvent.keyDown(box, { key: 'Enter' });
    expect(onSend).toHaveBeenCalledTimes(1);
    await userEvent.click(screen.getByRole('button', { name: '发送' }));
    expect(onSend).toHaveBeenCalledTimes(2);
  });

  it('does not send while an IME is composing', () => {
    const { onSend, box } = renderComposer('gengzhengshi');
    fireEvent.keyDown(box, { key: 'Enter', isComposing: true });
    fireEvent.keyDown(box, { key: 'Enter', keyCode: 229 });
    fireEvent.compositionStart(box);
    fireEvent.keyDown(box, { key: 'Enter' });
    expect(onSend).not.toHaveBeenCalled();
    fireEvent.compositionEnd(box);
    fireEvent.keyDown(box, { key: 'Enter' });
    expect(onSend).toHaveBeenCalledTimes(1);
  });

  it('blocks sending over 4,000 characters', () => {
    const { onSend, box } = renderComposer('长'.repeat(4_001));
    expect(screen.getByRole('alert')).toHaveTextContent(
      '要求超过 4,000 字符。内容已保留，请缩短后发送。',
    );
    expect(screen.getByRole('button', { name: '发送' })).toBeDisabled();
    expect(box).toHaveValue('长'.repeat(4_001));
    fireEvent.keyDown(box, { key: 'Enter' });
    expect(onSend).not.toHaveBeenCalled();
  });

  it('turns Send into Stop while generating', async () => {
    const onStop = vi.fn();
    render(
      <Composer
        value=""
        onChange={vi.fn()}
        action={{ id: 'auto', label: '自动' }}
        actions={[{ id: 'auto', label: '自动' }]}
        onAction={vi.fn()}
        onSend={vi.fn()}
        onStop={onStop}
        generating
        disabled={false}
        canSend={false}
        placeholder=""
        plusEntries={[]}
        inputRef={{ current: null }}
      />,
    );
    expect(screen.queryByRole('button', { name: '发送' })).not.toBeInTheDocument();
    await userEvent.click(screen.getByRole('button', { name: '停止' }));
    expect(onStop).toHaveBeenCalledTimes(1);
  });
});

describe('the app', () => {
  it('renders the assistant for every app', async () => {
    const user = userEvent.setup();
    render(<App />);
    expect(screen.getByRole('button', { name: '改写润色' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '生成预览' })).not.toBeInTheDocument();
    await openOverflow(user);
    await user.click(screen.getByRole('menuitemradio', { name: 'Excel' }));
    expect(screen.getByRole('button', { name: '整理这张表' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '修改方式：先问我' })).toBeInTheDocument();
    await openOverflow(user);
    await user.click(screen.getByRole('menuitemradio', { name: 'PowerPoint' }));
    expect(screen.getByRole('button', { name: '改进整份演示稿' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '修改方式：先问我' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /^任务：/ })).not.toBeInTheDocument();
  });

  it('keeps the conversation across Settings', async () => {
    const user = userEvent.setup();
    render(<App />);
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await screen.findByRole('region', { name: '草稿' }, { timeout: 5000 });
    await openPage(user, '模型设置');
    expect(screen.queryByRole('region', { name: '草稿' })).not.toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '返回工作台' }));
    expect(screen.getByRole('region', { name: '草稿' })).toBe(card);
    const thread = screen.getByRole('log', { name: '对话记录' });
    expect(within(thread).getByText('改写润色')).toBeInTheDocument();
  });

  it('shows the title in the header', () => {
    render(<App />);
    const header = screen.getByRole('banner');
    expect(within(header).getByText('三桥 AI')).toBeInTheDocument();
  });
});
