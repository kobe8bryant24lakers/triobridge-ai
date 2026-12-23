import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { UnsupportedEditError } from '../src/presentation/editing';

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

function renderPpt() {
  const onWrite = vi.fn();
  const bridge = createDemoBridge('powerpoint', onWrite);
  const read = vi.spyOn(bridge.presentation!, 'read');
  const apply = vi.spyOn(bridge.presentation!, 'apply');
  const readSelection = vi.spyOn(bridge, 'readSelection');
  render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { onWrite, read, apply, readSelection, access: bridge.presentation! };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
/** The thread's sent messages, without the change rows inside a card. */
async function sentMessages() {
  const log = await screen.findByRole('log', { name: '对话记录' });
  return Array.from(log.querySelectorAll<HTMLElement>('.assistant-message'));
}
const lastUserText = (messages: ChatMessage[]) =>
  String(messages.filter((message) => message.role === 'user').slice(-1)[0].content);
/** The live card, once `finished` earlier ones have become summaries. */
const changesCard = async (finished = 0) => {
  await waitFor(() =>
    expect(screen.queryAllByRole('group', { name: '幻灯片修改 · 已写入' })).toHaveLength(finished),
  );
  return screen.findByRole('region', { name: '幻灯片修改' });
};
async function pin(user: ReturnType<typeof userEvent.setup>, label: string) {
  await user.click(screen.getByRole('button', { name: '操作：自动' }));
  await user.click(screen.getByRole('menuitemradio', { name: label }));
}
const shorterTitle = JSON.stringify({
  summary: '标题更短',
  changes: [{ slideId: 'demo-1', shapeId: 'title', text: '回顾' }],
});
const NOT_IN_TEXT = '无法读取选区。请进入文本编辑状态，选中文字后重试。';

describe('slide changes from the PowerPoint box', () => {
  it('reads the selected slides on Send and applies at once', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(shorterTitle).mockResolvedValueOnce(shorterTitle);
    const { onWrite, read, apply, readSelection } = renderPpt();
    say('更简洁');
    const card = await changesCard();
    expect(read).toHaveBeenCalledWith('selected');
    expect(readSelection).not.toHaveBeenCalled();
    const [message] = await sentMessages();
    expect(within(message).getByText('修改选中的页')).toBeInTheDocument();
    expect(within(message).getByText('选中的 1 页 · 4 个对象')).toBeInTheDocument();
    // The proposal comes from the words and the slides read on Send.
    expect(await within(card).findByRole('checkbox', { name: '第 1 页 · 标题' })).toBeChecked();
    expect(lastUserText(reply.mock.calls[0][1])).toContain('更简洁');
    await user.click(within(card).getByRole('button', { name: '应用所选 1 项改动' }));
    await waitFor(() => expect(apply).toHaveBeenCalledTimes(1));
    expect(within(card).queryByRole('button', { name: '确认应用改动' })).toBeNull();
    expect(onWrite).toHaveBeenCalledWith(expect.stringContaining('演示编辑：标题更短'));
    expect(await within(card).findByText(/^已应用 \d+ 项改动$/)).toBeInTheDocument();
    // Applying is the write the card was for: the next Send reads the slides again.
    expect(await screen.findByRole('button', { name: '操作：自动' })).toBeInTheDocument();
    say('统一字体');
    await waitFor(() => expect(read).toHaveBeenCalledTimes(2));
    expect(await screen.findByRole('group', { name: '幻灯片修改 · 已写入' })).toBeInTheDocument();
  });

  it('counts the changes that were made, and says beside them what wasn’t', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      JSON.stringify({
        summary: '标题和正文更短',
        changes: [
          { slideId: 'demo-1', shapeId: 'title', text: '回顾' },
          { slideId: 'demo-1', shapeId: 'body-1', text: '响应缩短到 8 小时' },
        ],
      }),
    );
    const { apply } = renderPpt();
    apply.mockResolvedValueOnce({
      left: [{ slideId: 'demo-1', shapeId: 'body-1', why: 'changed' }],
      differs: [],
    });
    say('更简洁');
    const card = await changesCard();
    await user.click(await within(card).findByRole('button', { name: '应用所选 2 项改动' }));
    expect(await within(card).findByText('已应用 1 项改动')).toBeInTheDocument();
    // One slide was read, so its objects need no number.
    expect(within(card).getByText('没有应用 1 项：要点 1（发送后改过）')).toBeVisible();
    // It is done: the next request reads the slides again.
    expect(await screen.findByRole('button', { name: '操作：自动' })).toBeInTheDocument();
  });

  it('applies a second request for a gradient after a successful first write', async () => {
    const user = userEvent.setup();
    const { access, apply, read } = renderPpt();
    access.capabilities.gradient = 'picture';
    reply.mockResolvedValueOnce(shorterTitle).mockResolvedValueOnce(
      JSON.stringify({
        summary: '柔和渐变',
        changes: [],
        actions: [
          {
            kind: 'background',
            slideId: 'demo-1',
            fill: { kind: 'gradient', from: '#FAF8F2', to: '#DEEAE3' },
          },
        ],
      }),
    );
    say('更简洁');
    await user.click(await screen.findByRole('button', { name: '应用所选 1 项改动' }));
    await screen.findByText(/^已应用 \d+ 项改动$/);
    await pin(user, '修改选中的页');
    say('优化背景色，改得更漂亮些');
    const second = await changesCard(1);
    expect(await within(second).findByText(/双色渐变将作为背景图片写入/)).toBeInTheDocument();
    await user.click(within(second).getByRole('button', { name: '应用所选 1 项改动' }));
    expect(await within(second).findByText(/^已应用 \d+ 项改动$/)).toBeInTheDocument();
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).toHaveBeenCalledTimes(2);
    expect(apply.mock.calls[1][0].slides[0].shapes[0].text).toBe('回顾');
    expect(screen.queryByText(/方案已过期/)).toBeNull();
  });

  it('reads the last applied text on every new request in the same conversation', async () => {
    const { read, apply, onWrite } = renderPpt();
    let previous = '季度业务回顾';
    for (let round = 1; round <= 6; round++) {
      const title = `修订稿 ${round}`;
      reply.mockResolvedValueOnce(
        JSON.stringify({
          summary: '更新标题',
          changes: [{ slideId: 'demo-1', shapeId: 'title', text: title }],
        }),
      );
      say('更新这页标题');
      const card = await changesCard(round - 1);
      const button = await within(card).findByRole('button', { name: '应用所选 1 项改动' });
      expect(lastUserText(reply.mock.calls[round - 1][1])).toContain(previous);
      fireEvent.click(button);
      await within(card).findByText(/^已应用 \d+ 项改动$/);
      expect(apply.mock.calls[round - 1][0].slides[0].shapes[0].text).toBe(previous);
      expect(onWrite).toHaveBeenCalledTimes(round);
      expect(read).toHaveBeenCalledTimes(round);
      previous = title;
    }
  });

  it('lets the user omit an unsupported background when no write has started', async () => {
    const user = userEvent.setup();
    const { apply } = renderPpt();
    reply.mockResolvedValueOnce(
      JSON.stringify({
        ...JSON.parse(shorterTitle),
        actions: [
          {
            kind: 'background',
            slideId: 'demo-1',
            fill: { kind: 'image', imageId: 'missing', transparency: 0 },
          },
        ],
      }),
    );
    apply.mockRejectedValueOnce(new UnsupportedEditError('请在 PPTX 工作副本中复制此背景。'));
    say('优化标题和背景');
    const card = await changesCard();
    await user.click(await within(card).findByRole('button', { name: '应用所选 2 项改动' }));
    await within(card).findByText('请在 PPTX 工作副本中复制此背景。');
    expect(card).not.toHaveTextContent('方案已过期');
    await user.click(within(card).getByRole('checkbox', { name: '第 1 页 · 页面背景' }));
    await user.click(within(card).getByRole('button', { name: '应用所选 1 项改动' }));
    expect(await within(card).findByText(/^已应用 \d+ 项改动$/)).toBeInTheDocument();
    expect(apply.mock.calls[1][1].actions).toEqual([]);
  });

  it('reads the whole deck when the words ask', async () => {
    reply.mockResolvedValueOnce(
      JSON.stringify({
        summary: '第 2 页标题更短',
        changes: [{ slideId: 'demo-2', shapeId: 'title', text: '挑战' }],
      }),
    );
    const { read } = renderPpt();
    say('第 2 页标题改短');
    const card = await changesCard();
    expect(read).toHaveBeenCalledWith('all');
    const [message] = await sentMessages();
    expect(within(message).getByText(/^整份/)).toHaveTextContent('整份 3 页 · 12 个对象');
    expect(await within(card).findByRole('checkbox', { name: '第 2 页 · 标题' })).toBeChecked();
  });

  it('asks before reordering slides', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      JSON.stringify({
        summary: '调整页序',
        changes: [],
        slideOrder: ['demo-2', 'demo-1', 'demo-3'],
      }),
    );
    const { apply } = renderPpt();
    await pin(user, '修改选中的页');
    say('调换第 1 页和第 2 页');
    const card = await changesCard();
    await user.click(await within(card).findByRole('button', { name: '应用所选 1 项改动' }));
    expect(within(card).getByRole('button', { name: '确认应用改动' })).toBeInTheDocument();
    expect(apply).not.toHaveBeenCalled();
    await user.click(within(card).getByRole('button', { name: '确认应用改动' }));
    await waitFor(() => expect(apply).toHaveBeenCalledTimes(1));
    expect(await within(card).findByText(/^已应用 \d+ 项改动$/)).toBeInTheDocument();
  });

  it('offers the slide change when no text is selected', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(shorterTitle);
    const { read, readSelection } = renderPpt();
    readSelection.mockRejectedValue(new Error(NOT_IN_TEXT));
    await pin(user, '改写文案');
    say('更短');
    const [message] = await sentMessages();
    expect(await within(message).findByText(NOT_IN_TEXT)).toBeInTheDocument();
    expect(within(message).getByRole('button', { name: '重试' })).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
    await user.click(within(message).getByRole('button', { name: '改为修改选中的页' }));
    await changesCard();
    expect(read).toHaveBeenCalledWith('selected');
    const sent = await sentMessages();
    const instead = sent[sent.length - 1];
    expect(within(instead).getByText('修改选中的页')).toBeInTheDocument();
    expect(within(instead).getByText('更短')).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(lastUserText(reply.mock.calls[0][1])).toContain('更短');
  });

  it('shows a failed slide read with retry', async () => {
    const user = userEvent.setup();
    const { read } = renderPpt();
    read.mockRejectedValue(new Error('请在左侧缩略图中选中至少一页。'));
    say('更简洁');
    const [message] = await sentMessages();
    expect(await within(message).findByText('请在左侧缩略图中选中至少一页。')).toBeInTheDocument();
    expect(screen.queryByRole('region', { name: '幻灯片修改' })).toBeNull();
    await user.click(within(message).getByRole('button', { name: '重试' }));
    await waitFor(() => expect(read).toHaveBeenCalledTimes(2));
    const sent = await sentMessages();
    expect(
      await within(sent[sent.length - 1]).findByText('请在左侧缩略图中选中至少一页。'),
    ).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });
});

// Reading slides and Apply are shared with More tools, whose refusals send you to its Read step.
// The box has none: it asks for the slides and Send again. More tools keeps its wording.
describe("the PowerPoint box's refusals", () => {
  it('explains how to start a fresh slide read after a local cross-slide preview', async () => {
    const user = userEvent.setup();
    const { read } = renderPpt();
    say('把整稿背景改为米白色');
    const card = await changesCard();
    await within(card).findByRole('button', { name: /^应用所选 \d+ 项改动$/ });
    expect(read.mock.calls).toEqual([['selected'], ['all']]);
    say('精简每页的标题');
    expect(
      await within(card).findByText(
        '跨页背景已在本机预览。要让模型编辑整稿，请在缩略图中选中全部页面，将「修改结果」切换为「修改选中的页」后再发送。',
      ),
    ).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
    // Refine would reuse the local preview. Follow the message to read on Send instead.
    await user.click(screen.getByRole('button', { name: '操作：修改结果' }));
    await user.click(screen.getByRole('menuitemradio', { name: '修改选中的页' }));
    reply.mockResolvedValueOnce(shorterTitle);
    say('精简每页的标题');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(read.mock.calls).toEqual([['selected'], ['all'], ['all']]);
  });

  it('asks for the slides and Send again when Apply is refused, and Send reads them again', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(shorterTitle).mockResolvedValueOnce(shorterTitle);
    const { read, apply } = renderPpt();
    apply.mockRejectedValueOnce(
      new Error('页面或内容已变化，尚未应用改动。请重新读取并生成方案。'),
    );
    say('更简洁');
    const card = await changesCard();
    await user.click(await within(card).findByRole('button', { name: '应用所选 1 项改动' }));
    expect(
      await within(card).findByText('页面或内容已变化，尚未应用改动。请重新选中页面后再发送。'),
    ).toBeInTheDocument();
    expect(within(card).getByText('方案已过期。请重新选中页面后再发送。')).toBeInTheDocument();
    expect(card).not.toHaveTextContent(/重新读取|文件或模型已变化/);
    // The refused proposal takes no reply: Send is a new request, and reads the slides again.
    expect(screen.getByRole('button', { name: '操作：自动' })).toBeInTheDocument();
    say('更简洁');
    await waitFor(() => expect(read).toHaveBeenCalledTimes(2));
    const retry = await changesCard();
    await user.click(await within(retry).findByRole('button', { name: '应用所选 1 项改动' }));
    expect(await within(retry).findByText(/^已应用 \d+ 项改动$/)).toBeInTheDocument();
    expect(apply).toHaveBeenCalledTimes(2);
  });

  it('asks for the slides and Send again when they could not be read, and More tools to read again', async () => {
    const user = userEvent.setup();
    const { read } = renderPpt();
    read.mockRejectedValue(new Error('目标页面已经删除，请重新读取。'));
    say('更简洁');
    const [message] = await sentMessages();
    expect(
      await within(message).findByText('目标页面已经删除。请重新选中页面后再发送。'),
    ).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '更多工具…' }));
    const tools = screen.getByRole('region', { name: '更多工具' });
    await user.click(within(tools).getByRole('button', { name: '读取页面与对象' }));
    expect(await within(tools).findByText('目标页面已经删除，请重新读取。')).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });
});
