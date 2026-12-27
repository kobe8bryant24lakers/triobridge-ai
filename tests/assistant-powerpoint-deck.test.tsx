import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { planMessages } from '../src/presentation/plan';
import { pickTool } from './helpers/shell';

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
const proModel: ProfileState = { profiles: [astra], activeId: astra.id };

function renderPpt(profiles: ProfileState = withModel) {
  const onWrite = vi.fn();
  render(
    <Assistant
      bridge={createDemoBridge('powerpoint', onWrite)}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { onWrite };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
const log = () => screen.getByRole('log', { name: '对话记录' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
/** A new request with 做一份 PPT, chosen in "+". */
function makeDeck(text: string) {
  pickTool('做一份 PPT');
  say(text);
}
const layoutsOf = (count: number) =>
  Array.from({ length: count }, (_, i) =>
    i === 0 ? 'cover' : i === count - 1 ? 'closing' : 'bullets',
  );
const planJson = (count: number) =>
  JSON.stringify({
    title: '季度复盘',
    slides: layoutsOf(count).map((layout, i) => ({
      title: `第 ${i + 1} 页结论`,
      layout,
      points: ['要点'],
      sources: [],
    })),
  });
const deckJson = (count: number, prefix = '模型第') =>
  JSON.stringify({
    title: '模型标题',
    slides: layoutsOf(count).map((layout, i) => ({
      title: `${prefix} ${i + 1} 页`,
      layout,
      ...(layout === 'bullets' ? { bullets: ['内容'] } : { subtitle: '副标题' }),
      notes: '备注',
      sources: [],
    })),
  });
const lastUserText = (messages: ChatMessage[]) =>
  String(messages.filter((message) => message.role === 'user').slice(-1)[0].content);
/** A model call that waits until it is stopped. */
const held: typeof complete = (_model, _messages, signal) =>
  new Promise((_resolve, reject) =>
    signal?.addEventListener('abort', () =>
      reject(new DOMException('The operation was aborted.', 'AbortError')),
    ),
  );
const planCard = () => screen.getByRole('region', { name: '页面规划' });
const BUILD = /^按规划生成 \d+ 页$/;
const planRows = (card: HTMLElement) =>
  within(card).queryAllByRole('button', { name: /^第 \d+ 页 / });

async function buildDeck(user: ReturnType<typeof userEvent.setup>, words: string) {
  makeDeck(words);
  await waitFor(() => expect(planRows(planCard()).length).toBeGreaterThan(0));
  await user.click(within(planCard()).getByRole('button', { name: BUILD }));
  return screen.findByRole('region', { name: '演示稿' });
}

describe('decks from the PowerPoint box', () => {
  it('plans, builds and inserts a deck from the box', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(planJson(10)).mockResolvedValueOnce(deckJson(10));
    const { onWrite } = renderPpt();
    makeDeck('做一份 10 页的季度汇报');
    const message = within(log()).getAllByRole('article')[0];
    expect(within(message).getByText('做一份 PPT')).toBeInTheDocument();
    expect(within(message).getByText('10 页')).toBeInTheDocument();
    await waitFor(() => expect(planRows(planCard())).toHaveLength(10));
    await waitFor(() =>
      expect(within(planCard()).getByText('10 页', { selector: '.result-count' })).toBeVisible(),
    );
    // The plan comes first, from the words and the page count read from them.
    expect(reply.mock.calls[0][1]).toEqual(
      planMessages({ materials: [], includeImages: false }, '做一份 10 页的季度汇报', 10),
    );
    await user.click(within(planCard()).getByRole('button', { name: BUILD }));
    const deck = await screen.findByRole('region', { name: '演示稿' });
    expect(within(deck).getByText('10 页', { selector: '.result-count' })).toBeVisible();
    await user.click(await within(deck).findByRole('button', { name: '插入当前演示稿末尾' }));
    await waitFor(() =>
      expect(onWrite).toHaveBeenCalledWith(expect.stringContaining('插入 10 页')),
    );
    expect(await within(deck).findByText('已在末尾插入 10 页')).toBeInTheDocument();
    // Inserting is the write the card was for: the next Send is a new request.
    await waitFor(() => expect(screen.queryByText('修改上面的结果')).toBeNull());
  });

  it('refines the deck by reply', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(planJson(3))
      .mockResolvedValueOnce(deckJson(3))
      .mockResolvedValueOnce(deckJson(3, '更简洁第'));
    renderPpt();
    const deck = await buildDeck(user, '做一份 3 页的季度汇报');
    await within(deck).findByRole('button', { name: /^第 1 页：/ });
    expect(screen.getByText('修改上面的结果')).toBeInTheDocument();
    say('更简洁');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(3));
    expect(lastUserText(reply.mock.calls[2][1])).toContain('更简洁');
    const refined = within(log()).getAllByRole('article')[1];
    expect(within(refined).getByText('修改结果')).toBeInTheDocument();
    expect(within(refined).getByText('更简洁')).toBeInTheDocument();
    expect(
      await within(deck).findByRole('button', { name: '第 1 页：更简洁第 1 页' }),
    ).toBeInTheDocument();
  });

  it('gives the deck as many slides as a reply asks for', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(planJson(3))
      .mockResolvedValueOnce(deckJson(3))
      .mockResolvedValueOnce(deckJson(4))
      .mockResolvedValueOnce(deckJson(2));
    renderPpt();
    const deck = await buildDeck(user, '做一份 3 页的季度汇报');
    await within(deck).findByRole('button', { name: /^第 3 页：/ });
    say('加一页风险');
    await within(deck).findByRole('button', { name: /^第 4 页：/ });
    expect(within(deck).getByText('4 页', { selector: '.result-count' })).toBeVisible();
    expect(JSON.stringify(reply.mock.calls[2][1][0].content)).toContain('随之增减');
    say('只留两页');
    await waitFor(() =>
      expect(within(deck).queryByRole('button', { name: /^第 3 页：/ })).toBeNull(),
    );
  });

  it('sends a reply with Pro once it is turned on after the first draft', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(planJson(3))
      .mockResolvedValueOnce(deckJson(3))
      .mockResolvedValueOnce(deckJson(3, '按需求第'));
    renderPpt(proModel);
    const deck = await buildDeck(user, '做一份 3 页的季度汇报');
    await within(deck).findByRole('button', { name: /^第 1 页：/ });
    expect(reply.mock.calls[1][4]).toBe('presentation-deck');
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitemcheckbox', { name: '使用 GPT-6 Pro 推理' }));
    say('讲清楚如何验收');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(3));
    expect(reply.mock.calls[2][4]).toBe('presentation-pro');
    // The reply builds on the deck in the preview.
    expect(lastUserText(reply.mock.calls[2][1])).toContain('讲清楚如何验收');
  });

  it('stops and retries a plan', async () => {
    const user = userEvent.setup();
    reply.mockImplementationOnce(held).mockResolvedValueOnce(planJson(8));
    renderPpt();
    makeDeck('做一份季度汇报 PPT');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    // A second Send while the plan is coming is ignored.
    say('再做一份年度总结 PPT');
    expect(reply).toHaveBeenCalledTimes(1);
    expect(within(log()).getAllByRole('article')).toHaveLength(1);
    await user.click(screen.getByRole('button', { name: '停止' }));
    expect(await within(planCard()).findByText(/已停止/)).toBeInTheDocument();
    await user.click(within(planCard()).getByRole('button', { name: '重试' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(reply.mock.calls[1][1]).toEqual(reply.mock.calls[0][1]);
    await waitFor(() => expect(planRows(planCard())).toHaveLength(8));
    expect(within(planCard()).queryByText(/已停止/)).toBeNull();
  });

  it('keeps the deck design across requests and after discarding', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(planJson(8)).mockResolvedValueOnce(planJson(8));
    renderPpt();
    makeDeck('做一份季度汇报 PPT');
    await waitFor(() => expect(planRows(planCard())).toHaveLength(8));
    await user.click(within(planCard()).getByRole('button', { name: '设计' }));
    await user.click(within(planCard()).getByRole('radio', { name: '醒目' }));
    expect(within(planCard()).getByRole('radio', { name: '醒目' })).toBeChecked();
    await user.click(within(planCard()).getByRole('button', { name: '放弃' }));
    expect(within(log()).getByRole('group', { name: '页面规划 · 未使用' })).toBeInTheDocument();
    makeDeck('再做一份年度总结 PPT');
    await waitFor(() => expect(planRows(planCard())).toHaveLength(8));
    await user.click(within(planCard()).getByRole('button', { name: '设计' }));
    expect(within(planCard()).getByRole('radio', { name: '醒目' })).toBeChecked();
  });

  it('sends pasted text with a deck as one more source', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(planJson(8));
    renderPpt();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    fireEvent.change(screen.getByRole('textbox', { name: '参考内容' }), {
      target: { value: '本季度收入增长 18%。' },
    });
    makeDeck('做一份季度汇报 PPT');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(JSON.stringify(reply.mock.calls[0][1])).toContain('本季度收入增长 18%。');
    const message = within(log()).getAllByRole('article')[0];
    expect(within(message).getByRole('button', { name: /^粘贴的文字 · / })).toBeInTheDocument();
  });

  it('continues editing in a working copy', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(planJson(3)).mockResolvedValueOnce(deckJson(3));
    renderPpt();
    const deck = await buildDeck(user, '做一份 3 页的季度汇报');
    await user.click(await within(deck).findByRole('button', { name: '更多使用方式' }));
    await user.click(screen.getByRole('menuitem', { name: '在工作副本中继续编辑' }));
    const tools = await screen.findByRole('region', { name: '更多工具' });
    expect(within(tools).getByRole('radio', { name: '工作副本' })).toBeChecked();
    expect(
      await within(tools).findByRole('heading', { name: '编辑生成稿工作副本' }),
    ).toBeInTheDocument();
  });
});

describe("the PowerPoint box's insert refusals", () => {
  it('asks to check the slides and try again, never to read or send again', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(planJson(3)).mockResolvedValueOnce(deckJson(3));
    const bridge = createDemoBridge('powerpoint', vi.fn());
    vi.spyOn(bridge.presentation!, 'insert').mockRejectedValueOnce(
      new Error('文档、选区或内容已发生变化。请重新读取并确认写入位置。'),
    );
    render(
      <Assistant
        bridge={bridge}
        profiles={withModel}
        onChooseModel={vi.fn()}
        onSettings={vi.fn()}
        onBusyChange={vi.fn()}
      />,
    );
    const deck = await buildDeck(user, '做一份 3 页的季度汇报');
    await user.click(await within(deck).findByRole('button', { name: '插入当前演示稿末尾' }));
    expect(
      await within(deck).findByText('演示稿或插入位置已变化，尚未插入。请检查页面后再试。'),
    ).toBeInTheDocument();
    expect(deck).not.toHaveTextContent(/重新读取|再发送/);
  });
});
