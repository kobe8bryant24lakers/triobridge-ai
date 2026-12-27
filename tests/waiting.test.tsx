import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { PptCard, type PptCardProps } from '../src/components/assistant/powerpoint/PptCard';
import { waitingLabel } from '../src/components/assistant/result-meta';
import { ActionFooter } from '../src/components/workbench/ActionFooter';
import { Waiting } from '../src/components/workbench/Waiting';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import { assistantTasks } from '../src/core/tasks';
import type { HostBridge, HostKind } from '../src/core/types';
import { setUiLanguage, type UiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { pickTool } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
const never = () => new Promise<string>(() => {});

beforeEach(() => {
  reply.mockReset();
});
afterEach(() => {
  vi.useRealTimers();
  act(() => setUiLanguage('zh-CN'));
});
const pass = (ms: number) => act(() => vi.advanceTimersByTime(ms));

describe('a wait', () => {
  it('counts the seconds for the eye, and leaves them out of what is announced', () => {
    vi.useFakeTimers();
    render(<Waiting label="正在改写" model="DeepSeek" />);
    const status = screen.getByRole('status');
    // Nothing to count yet.
    expect(status).toHaveTextContent(/^正在改写DeepSeek$/);
    pass(6_000);
    const seconds = within(status).getByText(/6 秒/);
    expect(seconds).toHaveAttribute('aria-hidden', 'true');
    pass(59_000);
    expect(status).toHaveTextContent('1 分 5 秒');
    act(() => setUiLanguage('en'));
    pass(1_000);
    expect(status).toHaveTextContent('1m 6s');
  });

  it('says after 20 seconds that a model may be thinking, and only of a model', () => {
    vi.useFakeTimers();
    const { rerender } = render(<Waiting label="正在改写" model="DeepSeek" />);
    pass(19_000);
    expect(screen.queryByText(/先思考再回答/)).not.toBeInTheDocument();
    pass(1_000);
    expect(screen.getByText(/先思考再回答/)).toBeInTheDocument();
    rerender(<Waiting label="正在构建可编辑 PPT" />);
    expect(screen.queryByText(/先思考再回答/)).not.toBeInTheDocument();
  });
});

describe.each(['zh-CN', 'en'] as UiLanguage[])('what each task is doing in %s', (language) => {
  it.each(['word', 'excel', 'powerpoint'] as HostKind[])('%s names every one', (host) => {
    setUiLanguage(language);
    const labels = assistantTasks(host).map((task) => [task.id, waitingLabel(task, 'result')]);
    for (const [id, label] of labels) {
      expect(label, id).toMatch(language === 'en' ? /^[A-Z][a-z]+ing\b/ : /^正在/);
      expect(label, id).not.toMatch(/生成|Generating/);
    }
    // Ask and Chat both answer; nothing else sounds like another.
    const others = labels.filter(([id]) => id !== 'chat').map(([, label]) => label);
    expect(new Set(others).size).toBe(others.length);
  });

  it('names a change and an outline as such', () => {
    setUiLanguage(language);
    const [task] = assistantTasks('word');
    expect(waitingLabel(task, 'refine')).toBe(language === 'en' ? 'Revising' : '正在修改');
    expect(waitingLabel(task, 'outline')).toBe(
      language === 'en' ? 'Outlining the report' : '正在列提纲',
    );
  });
});

const model = { ...emptyProfile(), id: 'm', name: '测试模型', model: 'm', apiKey: 'k' };
const withModel: ProfileState = { profiles: [model], activeId: 'm' };
function word(): HostBridge {
  return {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn(async () => ({
      text: '项目第一阶段已经完成。',
      label: 'Word · 选区',
      replace: vi.fn(),
      dispose: vi.fn(async () => {}),
    })),
    prepareWrite: vi.fn(),
  };
}
function renderAssistant(bridge: HostBridge = word()) {
  render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return userEvent.setup();
}
const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}

describe('a card that waits', () => {
  it('is the wait and nothing else before there is a result', async () => {
    reply.mockImplementationOnce(never);
    renderAssistant();
    say('更正式一些');
    const card = await screen.findByRole('region', { name: '结果' });
    expect(within(card).getByRole('status')).toHaveTextContent('正在改写测试模型');
    expect(card).toHaveAttribute('aria-busy', 'true');
    expect(within(card).queryByRole('heading')).not.toBeInTheDocument();
    expect(within(card).queryByRole('button')).not.toBeInTheDocument();
    expect(card.querySelectorAll('.waiting__lines > span')).toHaveLength(4);
    // The next request can be typed meanwhile.
    expect(box()).toHaveAttribute('placeholder', '可以先输入下一条要求');
    expect(box()).toBeEnabled();
  });

  it('keeps an earlier result, and waits where the buttons were', async () => {
    reply.mockResolvedValueOnce('第一阶段已完成。').mockImplementationOnce(never);
    renderAssistant();
    say('更正式一些');
    const card = await screen.findByRole('region', { name: '草稿' });
    say('再短一点');
    const footer = within(card).getByRole('group', { name: '写入' });
    expect(await within(footer).findByRole('status')).toHaveTextContent('正在修改测试模型');
    expect(within(footer).queryByRole('button')).not.toBeInTheDocument();
    expect(within(card).getByRole('region', { name: '结果内容' })).toHaveTextContent('第一阶段');
    expect(card.querySelector('.waiting__lines')).toBeNull();
  });

  it('says it is outlining, then writing, a report', async () => {
    const outline = JSON.stringify({
      title: '三季度经营报告',
      sections: [
        { heading: '收入回顾', points: ['九月收入'], sources: [] },
        { heading: '下一步', points: ['继续增长'], sources: [] },
      ],
    });
    let answer!: (text: string) => void;
    reply
      .mockImplementationOnce(() => new Promise((done) => (answer = done)))
      .mockImplementationOnce(never);
    const user = renderAssistant({
      ...word(),
      capabilities: { ...word().capabilities, document: true },
    });
    await user.click(screen.getByRole('button', { name: '写报告…' }));
    await user.click(screen.getByRole('button', { name: '先列提纲' }));
    say('写三季度经营报告');
    const card = await screen.findByRole('region', { name: '结果' });
    expect(within(card).getByRole('status')).toHaveTextContent('正在列提纲');
    await act(async () => answer(outline));
    const footer = within(card).getByRole('group', { name: '报告提纲' });
    await user.click(within(footer).getByRole('button', { name: '按提纲生成报告' }));
    expect(await within(footer).findByRole('status')).toHaveTextContent('正在写报告');
    expect(within(card).getByLabelText('第 1 节标题')).toBeInTheDocument();
  });

  it("waits for a deck's plan as its whole card", async () => {
    reply.mockImplementationOnce(never);
    renderAssistant(createDemoBridge('powerpoint', vi.fn()));
    pickTool('做一份 PPT');
    say('做一份 3 页的季度汇报');
    const card = await screen.findByRole('region', { name: '页面规划' });
    expect(await within(card).findByRole('status')).toHaveTextContent('正在规划页面测试模型');
    expect(within(card).queryByRole('heading')).not.toBeInTheDocument();
    expect(within(card).queryByRole('button')).not.toBeInTheDocument();
  });
});

describe("a card's footer while it waits", () => {
  const buttons = { label: '写入', onDiscard: vi.fn(), discardDisabled: false };
  const primary = { label: '替换选区', onClick: vi.fn(), disabled: false };
  const waiting = { label: '正在修改', model: 'DeepSeek' };

  it('keeps its buttons for a moment, so a quick step never flashes', () => {
    vi.useFakeTimers();
    const { rerender } = render(<ActionFooter {...buttons} primary={primary} notes={['说明']} />);
    rerender(<ActionFooter {...buttons} primary={primary} notes={['说明']} waiting={waiting} />);
    pass(200);
    expect(screen.getByRole('button', { name: '替换选区' })).toBeInTheDocument();
    rerender(<ActionFooter {...buttons} primary={primary} notes={['说明']} />);
    pass(1_000);
    expect(screen.queryByRole('status')).not.toBeInTheDocument();
    rerender(<ActionFooter {...buttons} primary={primary} notes={['说明']} waiting={waiting} />);
    pass(250);
    expect(screen.getByRole('status')).toHaveTextContent('正在修改');
    expect(screen.queryByRole('button')).not.toBeInTheDocument();
    expect(screen.queryByText('说明')).not.toBeInTheDocument();
    rerender(<ActionFooter {...buttons} primary={primary} notes={['说明']} />);
    expect(screen.getByRole('button', { name: '替换选区' })).toBeInTheDocument();
    expect(screen.queryByRole('status')).not.toBeInTheDocument();
  });

  it('keeps the keyboard in the card when the button pressed gives way', () => {
    vi.useFakeTimers();
    const { rerender } = render(<ActionFooter {...buttons} primary={primary} />);
    screen.getByRole('button', { name: '替换选区' }).focus();
    const held = { ...primary, disabled: true };
    rerender(<ActionFooter {...buttons} primary={held} waiting={waiting} />);
    pass(250);
    const footer = screen.getByRole('group', { name: '写入' });
    expect(footer).toHaveFocus();
    rerender(<ActionFooter {...buttons} primary={primary} />);
    expect(footer).toHaveFocus();
  });

  it('gives the pressed button its focus back after a step too quick to wait for', () => {
    vi.useFakeTimers();
    const { rerender } = render(<ActionFooter {...buttons} primary={primary} />);
    const button = screen.getByRole('button', { name: '替换选区' });
    button.focus();
    rerender(
      <ActionFooter {...buttons} primary={{ ...primary, disabled: true }} waiting={waiting} />,
    );
    // Some browsers drop the focus of a button that can no longer be used; jsdom keeps it, so
    // the focus goes by way of a field that is taken away.
    const field = document.body.appendChild(document.createElement('input'));
    field.focus();
    field.remove();
    expect(document.body).toHaveFocus();
    pass(100);
    rerender(<ActionFooter {...buttons} primary={primary} />);
    expect(button).toHaveFocus();
  });

  it('leaves the focus alone when it is somewhere useful', () => {
    vi.useFakeTimers();
    const ui = (props: object) => (
      <>
        <input aria-label="别处" />
        <ActionFooter {...buttons} primary={primary} {...props} />
      </>
    );
    const { rerender } = render(ui({}));
    screen.getByLabelText('别处').focus();
    rerender(ui({ waiting }));
    pass(250);
    expect(screen.getByLabelText('别处')).toHaveFocus();
  });
});

describe('a PowerPoint card', () => {
  const card = (props: Partial<PptCardProps>) => (
    <PptCard
      panelRef={null}
      title="演示稿"
      onDismissNotice={vi.fn()}
      onDiscard={vi.fn()}
      discardDisabled
      bar={{ label: '使用这份草稿', primary: { label: '插入', onClick: vi.fn(), disabled: true } }}
      {...props}
    />
  );
  it('waits in its footer for a step on what it shows', () => {
    vi.useFakeTimers();
    render(card({ waiting: { label: '正在插入完整页面' } }));
    pass(250);
    expect(screen.getByRole('heading', { name: '演示稿' })).toBeInTheDocument();
    const footer = screen.getByRole('group', { name: '使用这份草稿' });
    expect(within(footer).getByRole('status')).toHaveTextContent('正在插入完整页面');
  });
});

it('reads as a sentence in either language in PowerPoint', async () => {
  reply.mockImplementation(never);
  act(() => setUiLanguage('en'));
  render(
    <Assistant
      bridge={createDemoBridge('powerpoint', vi.fn())}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  pickTool('Make a deck');
  const request = screen.getByRole('textbox', { name: 'Your request' });
  fireEvent.change(request, { target: { value: 'Make a deck: a 3-slide review' } });
  fireEvent.keyDown(request, { key: 'Enter' });
  const card = await screen.findByRole('region', { name: 'Slide plan' });
  await waitFor(() =>
    expect(within(card).getByRole('status')).toHaveTextContent('Planning slides测试模型'),
  );
  expect(request).toHaveAttribute('placeholder', 'You can type your next request');
});
