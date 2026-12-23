import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
vi.mock('../src/presentation/render', async (original) => ({
  ...(await original<typeof import('../src/presentation/render')>()),
  renderDeck: vi.fn().mockResolvedValue('rendered-pptx'),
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
  const insert = vi.spyOn(bridge.presentation!, 'insert');
  render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { onWrite, insert };
}

type User = ReturnType<typeof userEvent.setup>;
const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
/** The thread's sent messages. */
async function sentMessages() {
  const log = await screen.findByRole('log', { name: '对话记录' });
  return Array.from(log.querySelectorAll<HTMLElement>('.assistant-message'));
}
const lastUserText = (messages: ChatMessage[]) =>
  String(messages.filter((message) => message.role === 'user').slice(-1)[0].content);
const chartCard = () => screen.findByRole('region', { name: '图表' });
async function pin(user: User, label: string) {
  await user.click(screen.getByRole('button', { name: '操作：自动' }));
  await user.click(screen.getByRole('menuitemradio', { name: label }));
}
async function paste(user: User, text: string) {
  await user.click(screen.getByRole('button', { name: '添加内容' }));
  await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
  const area = screen.getByRole('textbox', { name: '参考内容' });
  // The panel takes focus on the next frame, before anything else is clicked.
  await waitFor(() => expect(area).toHaveFocus());
  fireEvent.change(area, { target: { value: text } });
}
async function attach(user: User, file: File) {
  await user.click(screen.getByRole('button', { name: '添加内容' }));
  await user.click(screen.getByRole('menuitem', { name: '参考文件…' }));
  await user.upload(screen.getByLabelText('选择素材文件'), file);
  await screen.findByRole('button', { name: '参考文件 · 1' });
}
const SALES = 'Month,Sales\nJan,120\nFeb,150';
const trend = JSON.stringify({ type: 'line', title: '销售趋势', reason: '看趋势用折线' });
const NO_DATA = '图表需要数据：用 + 粘贴文字 或 参考文件… 添加表格。';

describe('charts from the PowerPoint box', () => {
  it('recommends and inserts a chart from pasted data', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(trend);
    const { onWrite, insert } = renderPpt();
    await paste(user, SALES);
    say('用折线图看趋势');
    const card = await chartCard();
    const [message] = await sentMessages();
    expect(within(message).getByText('数据图表')).toBeInTheDocument();
    expect(within(message).getByText('粘贴的数据 · 2 行')).toBeInTheDocument();
    // The model recommends from the data, with the words.
    expect(await within(card).findByRole('heading', { name: '销售趋势' })).toBeInTheDocument();
    expect(lastUserText(reply.mock.calls[0][1])).toContain('"instruction":"用折线图看趋势"');
    expect(lastUserText(reply.mock.calls[0][1])).toContain('"Jan"');
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(within(card).queryByRole('button', { name: '确认插入图表页' })).toBeNull();
    expect(onWrite).toHaveBeenCalledWith(expect.stringContaining('插入 1 页'));
    expect(await within(card).findByText('已在末尾插入图表')).toBeInTheDocument();
  });

  it('uses the first table in the reference files', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(trend);
    renderPpt();
    await attach(user, new File([SALES], 'sales.csv', { type: 'text/csv' }));
    // The chart action sends without words.
    await pin(user, '数据图表');
    say('');
    const card = await chartCard();
    const [message] = await sentMessages();
    expect(within(message).getByText('sales.csv')).toBeInTheDocument();
    expect(await within(card).findByRole('heading', { name: '销售趋势' })).toBeInTheDocument();
    const sent = lastUserText(reply.mock.calls[0][1]);
    expect(sent).toContain('"Feb"');
    expect(sent).not.toContain('"instruction"');
  });

  it('stops before the model when there is no data', async () => {
    const user = userEvent.setup();
    renderPpt();
    await pin(user, '数据图表');
    say('');
    const [message] = await sentMessages();
    expect(within(message).getByText(NO_DATA)).toBeInTheDocument();
    expect(screen.queryByRole('region', { name: '图表' })).toBeNull();
    expect(reply).not.toHaveBeenCalled();
    // With data pasted, 重试 makes the chart.
    reply.mockResolvedValueOnce(trend);
    await paste(user, SALES);
    await user.click(within(message).getByRole('button', { name: '重试' }));
    const card = await chartCard();
    expect(await within(card).findByRole('heading', { name: '销售趋势' })).toBeInTheDocument();
    expect(reply).toHaveBeenCalledTimes(1);
  });

  it('says why pasted text is not a table, when no file has one', async () => {
    const user = userEvent.setup();
    renderPpt();
    await paste(user, '只有一行文字');
    await pin(user, '数据图表');
    say('');
    const [message] = await sentMessages();
    expect(
      within(message).getByText('请粘贴含表头、分类列及至少一列数值的数据。'),
    ).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });

  it('revises the chart by reply', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(trend)
      .mockResolvedValueOnce(
        JSON.stringify({ type: 'column', title: '各月销售对比', reason: '比较用柱形' }),
      );
    renderPpt();
    await paste(user, SALES);
    say('用折线图看趋势');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '销售趋势' });
    expect(await screen.findByRole('button', { name: '操作：修改结果' })).toBeInTheDocument();
    say('改成柱形图');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(lastUserText(reply.mock.calls[1][1])).toContain('改成柱形图');
    expect(await within(card).findByRole('heading', { name: '各月销售对比' })).toBeInTheDocument();
    expect(within(card).getByText('柱形图', { selector: '.result-count' })).toBeInTheDocument();
    const sent = await sentMessages();
    expect(within(sent[1]).getByText('修改结果')).toBeInTheDocument();
  });
});
