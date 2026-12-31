import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage, HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';
import { olderExcel } from './helpers/excel';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
// A diff that gives up: the card shows only the final text.
const giveUp = vi.hoisted(() => ({ value: false }));
vi.mock('../src/core/markup', async (original) => {
  const real = await original<typeof import('../src/core/markup')>();
  return {
    ...real,
    markupOf: (...args: Parameters<typeof real.markupOf>) =>
      giveUp.value ? undefined : real.markupOf(...args),
  };
});
const reply = vi.mocked(complete);
stubDialogMethods();

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
  giveUp.value = false;
});
afterEach(() => vi.unstubAllGlobals());

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };
const demoModel: ProfileState = { profiles: [], activeId: '' };

function renderAssistant(bridge: HostBridge, profiles: ProfileState = demoModel) {
  return render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}

const SOURCE = 'The cat sat on the mat.';
const RESULT = 'The dog sat on a mat.';

function officeWord(source = SOURCE) {
  const commit = vi.fn(async () => {});
  const bridge: HostBridge = {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn(async () => ({
      text: source,
      label: '测试选区',
      replace: vi.fn(async () => {}),
      dispose: vi.fn(async () => {}),
    })),
    prepareWrite: vi.fn(async () => ({ label: '替换测试选区', before: source, commit })),
  };
  return { bridge, commit };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const findCard = (name: string) => screen.findByRole('region', { name });
const thread = () => screen.getByRole('log', { name: '对话记录' });
const content = (card: HTMLElement) => within(card).getByRole('region', { name: '结果内容' });
const sent = (call: number) => reply.mock.calls[call][1] as ChatMessage[];
// The request's messages from the end: 1 is the last.
const fromEnd = (messages: ChatMessage[], n = 1) => messages[messages.length - n];

async function rewrite(answer = RESULT) {
  reply.mockResolvedValueOnce(answer);
  say('更正式一些');
  return findCard('草稿');
}
const changes = (card: HTMLElement) =>
  within(content(card)).getAllByRole('button', { name: /删除：|插入：|已拒绝/ });
// A refined rewrite still reads as tracked changes against the original; this shows its text.
async function finalView(card: HTMLElement) {
  await userEvent.click(within(card).getByRole('radio', { name: '最终稿' }));
}
async function reject(card: HTMLElement, index: number) {
  changes(card)[index].focus();
  await userEvent.keyboard('{Enter}');
  await userEvent.click(screen.getByRole('menuitemradio', { name: '拒绝' }));
}

describe('reviewing a rewrite', () => {
  it('shows tracked changes, and a rejected change is not written', async () => {
    const user = userEvent.setup();
    const { bridge, commit } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    expect(within(card).getByRole('radio', { name: '修订' })).toHaveAttribute(
      'aria-checked',
      'true',
    );
    expect(within(card).getByRole('radio', { name: '最终稿' })).toBeInTheDocument();
    expect(within(card).getByText('2 处修改')).toBeInTheDocument();
    expect(changes(card)[0]).toHaveTextContent(/删除：cat.*插入：dog/);
    await reject(card, 0);
    expect(within(card).getByText('接受 1 / 2 处修改')).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('The cat sat on a mat.'));
  });

  it('rejecting every change disables writing', async () => {
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await reject(card, 0);
    await reject(card, 1);
    expect(within(card).getByRole('button', { name: '替换选区' })).toBeDisabled();
  });

  it('checks the figures of the demo rewrite', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    expect(within(card).getByText('原文中的 2 个数字都已保留')).toBeInTheDocument();
  });

  it('checks figures in the text as reviewed', async () => {
    const { bridge } = officeWord('Revenue was 18 million, said the team in Beijing.');
    renderAssistant(bridge, withModel);
    const card = await rewrite('Revenue was high, said the team in Shanghai.');
    expect(within(card).getByText('草稿缺少：18')).toBeInTheDocument();
    await reject(card, 0);
    expect(within(card).getByText('原文中的 1 个数字都已保留')).toBeInTheDocument();
  });

  it('rejects a change from the keyboard, and focus returns to it', async () => {
    const user = userEvent.setup();
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    changes(card)[0].focus();
    await user.keyboard('{Enter}');
    expect(screen.getByRole('menu', { name: '修改 1/2' })).toBeInTheDocument();
    expect(screen.getByRole('menuitemradio', { name: '接受' })).toHaveFocus();
    await user.keyboard('{ArrowDown}{Enter}');
    expect(within(card).getByText('接受 1 / 2 处修改')).toBeInTheDocument();
    expect(changes(card)[0]).toHaveFocus();
    expect(changes(card)[0]).toHaveTextContent('cat');
  });

  it('copies the text as reviewed', async () => {
    const user = userEvent.setup();
    const writeText = vi.fn().mockResolvedValue(undefined);
    vi.stubGlobal('navigator', { ...navigator, clipboard: { writeText } });
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await reject(card, 1);
    await user.click(within(card).getByRole('button', { name: '复制' }));
    expect(writeText).toHaveBeenCalledWith('The dog sat on the mat.');
  });

  it('shows the final text when switched', async () => {
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await reject(card, 0);
    await finalView(card);
    expect(content(card)).toHaveTextContent('The cat sat on a mat.');
    expect(within(content(card)).queryAllByRole('button', { name: /删除：|插入：/ })).toHaveLength(
      0,
    );
  });

  it('shows only the final text for a formatted result', async () => {
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite('# 标题\n\n正文');
    expect(within(card).getByRole('radio', { name: '修订' })).toBeDisabled();
    expect(within(card).getByText('含格式的结果只显示最终稿')).toBeInTheDocument();
  });

  it('shows only the final text when the changes are too many to mark', async () => {
    giveUp.value = true;
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    expect(within(card).getByRole('radio', { name: '修订' })).toBeDisabled();
    expect(within(card).getByText('改动太多，无法逐处标注')).toBeInTheDocument();
  });
});

describe('refining the live result', () => {
  it('修改结果 is the default once a result is live, and sends the draft with the new words', async () => {
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    expect(screen.getByRole('button', { name: '操作：修改结果' })).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', '要怎么改？例如：再短一点');
    await finalView(card);
    reply.mockResolvedValueOnce('The dog sat.');
    say('再短一点');
    await waitFor(() => expect(content(card)).toHaveTextContent('The dog sat.'));
    const request = sent(1);
    expect(fromEnd(request)).toEqual({ role: 'user', content: '再短一点' });
    expect(fromEnd(request, 2)).toEqual({ role: 'assistant', content: RESULT });
    // Refine reads nothing.
    expect(bridge.readSelection).toHaveBeenCalledTimes(1);
    const messages = within(thread()).getAllByRole('article');
    expect(messages).toHaveLength(2);
    expect(within(messages[1]).getByText('修改结果')).toBeInTheDocument();
    expect(within(messages[1]).getByText('再短一点')).toBeInTheDocument();
    expect(within(messages[1]).queryByRole('button', { name: /选区/ })).not.toBeInTheDocument();
    expect(within(messages[1]).queryByRole('button', { name: '换成…' })).not.toBeInTheDocument();
    expect(box()).toHaveValue('');
  });

  it('a refinement builds on the reviewed text and keeps the earlier turns', async () => {
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await reject(card, 0);
    await finalView(card);
    reply.mockResolvedValueOnce('The cat sat on a rug.');
    say('换个词');
    await waitFor(() => expect(content(card)).toHaveTextContent('The cat sat on a rug.'));
    reply.mockResolvedValueOnce('The cat sat.');
    say('再短一点');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(3));
    const request = JSON.stringify(sent(2));
    expect(request).toContain('The cat sat on a mat.');
    expect(request).toContain('换个词');
    expect(request).toContain('The cat sat on a rug.');
    expect(request).not.toContain(RESULT);
  });

  it('a refinement builds on a hand edit, not on the answer before it', async () => {
    const user = userEvent.setup();
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await user.click(within(card).getByRole('button', { name: '编辑' }));
    fireEvent.change(within(card).getByLabelText('编辑结果'), {
      target: { value: 'A hand-made line.' },
    });
    await user.click(within(card).getByRole('button', { name: '完成编辑' }));
    reply.mockResolvedValueOnce('A better hand-made line.');
    say('保留这句');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(fromEnd(sent(1), 2)).toEqual({ role: 'assistant', content: 'A hand-made line.' });
    expect(JSON.stringify(sent(1))).not.toContain(RESULT);
  });

  it('a reply that arrives after Stop is ignored, and the draft stays', async () => {
    const user = userEvent.setup();
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    let finish!: (value: string) => void;
    reply.mockImplementationOnce(
      () =>
        new Promise<string>((resolve) => {
          finish = resolve;
        }),
    );
    say('加一个标题');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    const signal = reply.mock.calls[1][2];
    await user.click(screen.getByRole('button', { name: '停止' }));
    expect(signal?.aborted).toBe(true);
    await act(async () => finish('A late reply.'));
    expect(content(card)).toHaveTextContent('dog');
    expect(screen.queryByText('A late reply.')).not.toBeInTheDocument();
  });

  it('a new request sends nothing of the run before it', async () => {
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    await rewrite();
    reply.mockResolvedValueOnce('The dog sat.');
    say('旧要求：再短一点');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(screen.queryByRole('button', { name: '停止' })).toBeNull());
    await userEvent.click(screen.getByRole('button', { name: '操作：修改结果' }));
    await userEvent.click(screen.getByRole('menuitemradio', { name: '自动' }));
    reply.mockResolvedValueOnce('A new answer.');
    say('新的要求');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(3));
    const request = JSON.stringify(sent(2));
    expect(request).toContain('新的要求');
    expect(request).toContain(SOURCE);
    expect(request).not.toContain('旧要求');
    expect(request).not.toContain(RESULT);
    expect(request).not.toContain('The dog sat.');
  });

  it('a refine chip sends that refinement', async () => {
    const user = userEvent.setup();
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    await rewrite();
    reply.mockResolvedValueOnce('The dog sat.');
    const chips = screen.getByRole('group', { name: '快速修改' });
    await user.click(within(chips).getByRole('button', { name: '更简短' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(fromEnd(sent(1))).toEqual({ role: 'user', content: '更简短' });
    const refined = within(thread()).getAllByRole('article')[1];
    expect(within(refined).getByText('修改结果')).toBeInTheDocument();
    expect(within(refined).getByText('更简短')).toBeInTheDocument();
  });

  it('a failed refinement keeps the draft, and 重试 sends it again without a lost turn', async () => {
    const user = userEvent.setup();
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await finalView(card);
    reply.mockRejectedValueOnce(new Error('网络异常'));
    say('再短一点');
    expect(await within(card).findByText('网络异常')).toBeInTheDocument();
    expect(content(card)).toHaveTextContent('dog');
    reply.mockResolvedValueOnce('The dog sat.');
    await user.click(within(card).getByRole('button', { name: '重试' }));
    await waitFor(() => expect(content(card)).toHaveTextContent('The dog sat.'));
    expect(sent(2)).toEqual(sent(1));
  });

  it('an invalid formula from a refinement does not replace the valid one', async () => {
    reply.mockResolvedValueOnce('=SUM(A2:D2)');
    const bridge: HostBridge = {
      host: 'excel',
      mode: 'office',
      capabilities: { read: true, replace: false, insert: false, formula: true, slides: false },
      formulaTarget: async () => ({
        address: 'Sheet1!E2',
        worksheetId: 'w1',
        context: '{"target":"E2"}',
        label: 'Sheet1!E2 · 表格 A1:E5',
      }),
      readSelection: vi.fn(),
      prepareWrite: vi.fn(),
    };
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    reply.mockResolvedValueOnce('这不是一个公式。');
    say('改成平均值');
    expect(await within(card).findByText(/不是有效的单行 Excel 公式/)).toBeInTheDocument();
    expect(content(card)).toHaveTextContent('=SUM(A2:D2)');
    expect(within(card).getByRole('button', { name: '写入 Sheet1!E2' })).toBeEnabled();
  });

  it('the demo keeps its preview when asked to refine', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    const before = content(card).textContent;
    say('再短一点');
    expect(await within(card).findByText(/演示模型已保留当前预览/)).toBeInTheDocument();
    expect(content(card).textContent).toBe(before);
  });

  it('自动 chosen from the menu sends a new request instead', async () => {
    const user = userEvent.setup();
    const { bridge } = officeWord();
    renderAssistant(bridge, withModel);
    await rewrite();
    await user.click(screen.getByRole('button', { name: '操作：修改结果' }));
    await user.click(screen.getByRole('menuitemradio', { name: '自动' }));
    reply.mockResolvedValueOnce('A summary.');
    say('总结一下');
    expect(await findCard('摘要')).toBeInTheDocument();
    expect(bridge.readSelection).toHaveBeenCalledTimes(2);
  });

  it('after 替换选区 the action returns to 自动', async () => {
    const user = userEvent.setup();
    const { bridge, commit } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(commit).toHaveBeenCalled());
    expect(screen.getByRole('button', { name: '操作：自动' })).toBeInTheDocument();
  });
});

describe('editing a result', () => {
  it('edits a table cell in the visual editor, and switches to JSON', async () => {
    const user = userEvent.setup();
    renderAssistant(olderExcel());
    say('新建一个项目跟踪表');
    const card = await findCard('新工作表');
    // The sheet is some 400 buttons, one per cell. Finding one by its role names them all, which
    // takes half a second each time: enough for a busy machine to run out of time.
    const button = (name: string) =>
      card.querySelector<HTMLElement>(`button[aria-label="${name}"]`) ??
      within(card).getByText(name).closest('button')!;
    await user.click(button('编辑'));
    const cells = within(card).getByRole('region', { name: '选择要编辑的单元格' });
    await user.click(cells.querySelector('button')!);
    fireEvent.change(within(card).getByLabelText('单元格内容'), {
      target: { value: '已核对的任务' },
    });
    await user.click(button('应用单元格修改'));
    await user.click(button('编辑 JSON'));
    expect((within(card).getByLabelText('编辑结果') as HTMLTextAreaElement).value).toContain(
      '已核对的任务',
    );
    await user.click(button('可视化编辑'));
    await user.click(button('完成编辑'));
    expect(content(card)).toHaveTextContent('已核对的任务');
  });

  it('a hand edit is what gets written, and 取消本轮编辑 restores the result', async () => {
    const user = userEvent.setup();
    const { bridge, commit } = officeWord();
    renderAssistant(bridge, withModel);
    const card = await rewrite();
    await user.click(within(card).getByRole('button', { name: '编辑' }));
    fireEvent.change(within(card).getByLabelText('编辑结果'), {
      target: { value: 'A hand-made line.' },
    });
    await user.click(within(card).getByRole('button', { name: '取消本轮编辑' }));
    expect(content(card)).toHaveTextContent('dog');
    await user.click(within(card).getByRole('button', { name: '编辑' }));
    fireEvent.change(within(card).getByLabelText('编辑结果'), {
      target: { value: 'A hand-made line.' },
    });
    await user.click(within(card).getByRole('button', { name: '完成编辑' }));
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('A hand-made line.'));
  });
});
