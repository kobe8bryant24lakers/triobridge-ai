import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { generalInstruction } from '../src/core/conversation';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import { askTask } from '../src/core/tasks';
import type { ChatMessage, HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { NO_SELECTION } from '../src/office/bridge';
import { createDemoBridge } from '../src/office/demo';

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
const demoModel: ProfileState = { profiles: [], activeId: '' };

function renderAssistant(bridge: HostBridge, profiles: ProfileState = withModel) {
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

function officeWord(readSelection: HostBridge['readSelection']): HostBridge {
  return {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection,
    prepareWrite: vi.fn(),
  };
}

const selected = () => vi.fn().mockResolvedValue({ text: '本季度收入增长。', label: 'Word' });
const nothingSelected = () => vi.fn().mockRejectedValue(new Error(NO_SELECTION));

const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const thread = () => screen.getByRole('log');
const messages = () => within(thread()).getAllByRole('article');
const sent = (call: number): ChatMessage[] => reply.mock.calls[call][1];
/** Waits until the live card is an answer showing this text. */
const answered = (text: string) =>
  waitFor(() => expect(screen.getByRole('region', { name: '回答' })).toHaveTextContent(text));
/** The general path's request: the guidance, the pairs in order, then the question. */
const general = (pairs: [string, string][], question: string): ChatMessage[] => [
  { role: 'system', content: generalInstruction('word') },
  ...pairs.flatMap(([q, a]): ChatMessage[] => [
    { role: 'user', content: q },
    { role: 'assistant', content: a },
  ]),
  { role: 'user', content: question },
];

describe('follow-ups', () => {
  it('after an answer, Send asks a follow-up with the earlier pair', async () => {
    reply.mockResolvedValueOnce('重点是收入增长。').mockResolvedValueOnce('来自新客户。');
    const read = selected();
    renderAssistant(officeWord(read));
    say('这段的重点是什么？');
    await answered('重点是收入增长');
    expect(screen.getByRole('button', { name: '操作：追问' })).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', '继续提问，例如：举个例子');
    say('增长来自哪里？');
    await answered('来自新客户');
    const request = sent(1);
    expect(request).toHaveLength(4);
    expect(request[0].role).toBe('system');
    expect(String(request[0].content)).toContain(askTask().instruction);
    expect(request[1]).toEqual({ role: 'user', content: '这段的重点是什么？' });
    expect(request[2]).toEqual({ role: 'assistant', content: '重点是收入增长。' });
    expect(JSON.parse(String(request[3].content))).toMatchObject({
      requirements: '增长来自哪里？',
      documentContent: '本季度收入增长。',
    });
    // A follow-up reads on Send, like any request.
    expect(read).toHaveBeenCalledTimes(2);
    const followUp = messages()[1];
    expect(within(followUp).getByText('追问')).toBeInTheDocument();
    expect(within(followUp).getByText('含前 1 轮问答')).toBeInTheDocument();
    expect(within(followUp).getByRole('button', { name: '选区 · 8 字' })).toBeInTheDocument();
  });

  it('earlier answers stay open in the thread, with Copy', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce('## 结论\n\n重点是收入增长。')
      .mockResolvedValueOnce('来自新客户。');
    renderAssistant(officeWord(selected()));
    say('这段的重点是什么？');
    await answered('重点是收入增长');
    say('增长来自哪里？');
    await answered('来自新客户');
    const earlier = within(thread()).getByRole('group', { name: '回答' });
    expect(within(earlier).getByRole('heading', { name: '结论' })).toBeInTheDocument();
    expect(earlier).toHaveTextContent('重点是收入增长。');
    expect(within(thread()).queryByRole('group', { name: '回答 · 未使用' })).toBeNull();
    await user.click(within(earlier).getByRole('button', { name: '复制' }));
    expect(await within(earlier).findByRole('status')).toHaveTextContent('结果已复制。');
    expect(await navigator.clipboard.readText()).toBe('## 结论\n\n重点是收入增长。');
  });

  it('a follow-up with nothing selected goes on the general path with the earlier pair', async () => {
    reply.mockResolvedValueOnce('先连接模型。').mockResolvedValueOnce('在「设置」里添加。');
    renderAssistant(officeWord(nothingSelected()));
    say('这个插件怎么用？');
    await answered('先连接模型');
    say('怎么连接？');
    await answered('在「设置」里添加');
    expect(sent(1)).toEqual(general([['这个插件怎么用？', '先连接模型。']], '怎么连接？'));
  });

  it('the chip counts exactly the pairs sent', async () => {
    for (const answer of ['一。', '二。', '三。', '四。']) reply.mockResolvedValueOnce(answer);
    renderAssistant(officeWord(nothingSelected()));
    say('第一个问题？');
    await answered('一');
    say('第二个问题？');
    await answered('二');
    say('第三个问题？');
    await answered('三');
    say('第四个问题？');
    await answered('四');
    const chips = messages().map(
      (message) => message.querySelector('.assistant-chip--static')?.textContent ?? '',
    );
    expect(chips).toEqual(['', '含前 1 轮问答', '含前 2 轮问答', '含前 3 轮问答']);
    expect(sent(3)).toEqual(
      general(
        [
          ['第一个问题？', '一。'],
          ['第二个问题？', '二。'],
          ['第三个问题？', '三。'],
        ],
        '第四个问题？',
      ),
    );
  });

  it('a 对话 follow-up never reads', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('先写下目标。').mockResolvedValueOnce('再拆成小步。');
    const read = selected();
    renderAssistant(officeWord(read));
    await user.click(screen.getByRole('button', { name: '操作：自动' }));
    await user.click(screen.getByRole('menuitemradio', { name: '对话' }));
    say('怎样拆解一个复杂的问题？');
    await answered('先写下目标');
    expect(screen.getByRole('button', { name: '操作：追问' })).toBeInTheDocument();
    say('然后呢？');
    await answered('再拆成小步');
    expect(read).not.toHaveBeenCalled();
    expect(sent(1)).toEqual(general([['怎样拆解一个复杂的问题？', '先写下目标。']], '然后呢？'));
    expect(within(messages()[1]).getByText('追问')).toBeInTheDocument();
  });

  it('Stop and Retry on a follow-up resend the same history', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce('先连接模型。')
      .mockImplementationOnce(
        (_model, _messages, signal) =>
          new Promise((_, reject) =>
            signal?.addEventListener('abort', () => reject(new Error('已取消生成。'))),
          ),
      )
      .mockResolvedValueOnce('在「设置」里添加。');
    const read = nothingSelected();
    renderAssistant(officeWord(read));
    say('这个插件怎么用？');
    await answered('先连接模型');
    say('怎么连接？');
    await user.click(await screen.findByRole('button', { name: '停止' }));
    expect(await screen.findByText('已停止。')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '重试' }));
    await answered('在「设置」里添加');
    expect(sent(2)).toEqual(sent(1));
    expect(sent(2)).toEqual(general([['这个插件怎么用？', '先连接模型。']], '怎么连接？'));
    // Retry asks again without reading.
    expect(read).toHaveBeenCalledTimes(2);
  });

  it('New conversation clears the chain', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('先连接模型。').mockResolvedValueOnce('可以在设置里。');
    renderAssistant(officeWord(nothingSelected()));
    say('这个插件怎么用？');
    await answered('先连接模型');
    await user.click(screen.getByRole('button', { name: '新对话' }));
    expect(screen.getByRole('button', { name: '操作：自动' })).toBeInTheDocument();
    say('模型在哪里设置？');
    await answered('可以');
    expect(sent(1)).toEqual(general([], '模型在哪里设置？'));
    expect(within(thread()).queryByText('追问')).toBeNull();
    expect(within(thread()).queryByText(/含前/)).toBeNull();
  });

  it('换成… on a follow-up runs fresh, without the history', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce('先连接模型。')
      .mockResolvedValueOnce('在「设置」里添加。')
      .mockResolvedValueOnce('打开设置即可。');
    renderAssistant(officeWord(nothingSelected()));
    say('这个插件怎么用？');
    await answered('先连接模型');
    say('怎么连接？');
    await answered('在「设置」里添加');
    await user.click(within(messages()[1]).getByRole('button', { name: '换成…' }));
    await user.click(screen.getByRole('menuitem', { name: '换成 对话' }));
    await answered('打开设置即可');
    expect(sent(2)).toEqual(general([], '怎么连接？'));
    const redone = messages()[2];
    expect(within(redone).getByText('对话')).toBeInTheDocument();
    expect(within(redone).queryByText(/含前/)).toBeNull();
  });

  it('inserting an answer turns the default back to 自动', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('重点是收入增长。');
    renderAssistant(createDemoBridge('word', vi.fn()));
    say('这段的重点是什么？');
    await answered('重点是收入增长');
    expect(screen.getByRole('button', { name: '操作：追问' })).toBeInTheDocument();
    const card = screen.getByRole('region', { name: '回答' });
    await user.click(within(card).getByRole('button', { name: '更多写入方式' }));
    await user.click(screen.getByRole('menuitem', { name: '插入到光标处' }));
    expect(await within(card).findByText('已插入到光标处')).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '操作：自动' })).toBeInTheDocument();
    // Follow up stays in the menu.
    await user.click(screen.getByRole('button', { name: '操作：自动' }));
    expect(screen.getByRole('menuitemradio', { name: '追问' })).toBeInTheDocument();
  });

  it('the demo model answers follow-ups too', async () => {
    renderAssistant(createDemoBridge('word', vi.fn()), demoModel);
    say('这段的重点是什么？');
    await answered('演示回答');
    say('举个例子？');
    await waitFor(() => expect(messages()).toHaveLength(2));
    await answered('演示回答');
    expect(within(messages()[1]).getByText('追问')).toBeInTheDocument();
    expect(within(messages()[1]).getByText('含前 1 轮问答')).toBeInTheDocument();
    expect(screen.getByText('固定演示样例 · 未调用 AI')).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });

  it("the follow-up's tag and chip follow a language switch", async () => {
    reply.mockResolvedValueOnce('先连接模型。').mockResolvedValueOnce('在「设置」里添加。');
    renderAssistant(officeWord(nothingSelected()));
    say('这个插件怎么用？');
    await answered('先连接模型');
    say('怎么连接？');
    await answered('在「设置」里添加');
    act(() => setUiLanguage('en'));
    const followUp = messages()[1];
    expect(within(followUp).getByText('Follow up')).toBeInTheDocument();
    expect(within(followUp).getByText('With 1 earlier Q&A')).toBeInTheDocument();
    expect(within(thread()).getByRole('group', { name: 'Answer' })).toBeInTheDocument();
  });
});
