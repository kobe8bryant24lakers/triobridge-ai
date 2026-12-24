import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { DEFAULT_THEME, renderDeck } from '../src/presentation/render';
import type { PresentationAccess } from '../src/presentation/types';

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
  vi.mocked(renderDeck).mockClear();
});

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };

function renderPpt(details?: PresentationAccess['details']) {
  const onWrite = vi.fn();
  const bridge = createDemoBridge('powerpoint', onWrite);
  if (details) bridge.presentation!.details = details;
  const insert = vi.spyOn(bridge.presentation!, 'insert');
  const read = vi.spyOn(bridge.presentation!, 'read');
  render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { onWrite, insert, read, presentation: bridge.presentation! };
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
const NO_DATA =
  '图表需要数字：写在要求里，例如“Q1 10、Q2 12、Q3 15”；或选中有数字的页；也可以用 + 添加文字或文件。';
/** What a model answers when it takes a chart's figures from text. */
const taken = (change: object = {}) =>
  JSON.stringify({
    type: 'column',
    title: '前三季度营收',
    reason: '比较各季度用柱形图',
    unit: '万元',
    headers: ['季度', '营收'],
    rows: [
      ['Q1', 10],
      ['Q2', 12],
      ['Q3', 15],
    ],
    ...change,
  });
/** The deck last drawn for a download or an insert: its one slide, and the table it shows. */
function drawn() {
  const [deck, context] = vi.mocked(renderDeck).mock.calls.slice(-1)[0];
  return { slide: deck.slides[0], table: context.materials[0].tables[0] };
}
const rowsOf = (card: HTMLElement) =>
  within(card)
    .getAllByRole('row')
    .map((row) => Array.from(row.children, (cell) => cell.textContent));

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
    const { read } = renderPpt();
    // Nothing is selected, and the request has no figures.
    read.mockRejectedValue(new Error('请在左侧缩略图中选中至少一页。'));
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

  it('says what to do when the pasted text has no figures either', async () => {
    const user = userEvent.setup();
    const { read } = renderPpt();
    read.mockRejectedValue(new Error('请在左侧缩略图中选中至少一页。'));
    await paste(user, '只有一行文字');
    await pin(user, '数据图表');
    say('');
    const [message] = await sentMessages();
    expect(within(message).getByText(NO_DATA)).toBeInTheDocument();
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

describe('charts from plain text', () => {
  const REQUEST = '把 Q1–Q3 营收 10、12、15 万元做成柱形图';

  it('makes a chart from the figures in the request', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(taken());
    const { insert, read } = renderPpt();
    say(REQUEST);
    const card = await chartCard();
    expect(await within(card).findByRole('heading', { name: '前三季度营收' })).toBeInTheDocument();
    // Nothing was read: the request has the figures, and the model gets them as they are.
    expect(read).not.toHaveBeenCalled();
    const [message] = await sentMessages();
    expect(message).not.toHaveTextContent('选中');
    const sent = JSON.parse(lastUserText(reply.mock.calls[0][1]));
    expect(sent).toEqual({ request: { instruction: REQUEST }, materials: [] });
    // The card shows the data, open, and says that its figures are the request's own.
    expect(within(card).getByText('柱形图', { selector: '.result-count' })).toBeInTheDocument();
    expect(
      within(card).getByText('数据从你的要求中整理，3 个数字都能在原文中找到。'),
    ).toBeInTheDocument();
    expect(rowsOf(card)).toEqual([
      ['季度', '营收'],
      ['Q1', '10'],
      ['Q2', '12'],
      ['Q3', '15'],
    ]);
    expect(within(card).getByRole('table')).toBeVisible();
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(insert.mock.calls[0][3]).toBeUndefined();
    const { slide, table } = drawn();
    expect(slide).toMatchObject({
      title: '前三季度营收',
      layout: 'chart',
      chart: { type: 'column', category: 0, series: [1], unit: '万元' },
      // The audience is not told that it came from a request; the notes are.
      sources: [],
    });
    expect(slide.notes).toContain('你的要求');
    expect(table.rows).toEqual([
      ['Q1', '10'],
      ['Q2', '12'],
      ['Q3', '15'],
    ]);
    expect(await within(card).findByText('已在末尾插入图表')).toBeInTheDocument();
  });

  it('reads the selected slide when the request has no figures, and goes in after it', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      taken({
        title: '响应时间缩短',
        unit: '小时',
        headers: ['阶段', '响应时间'],
        rows: [
          ['优化前', 24],
          ['优化后', 8],
        ],
      }),
    );
    const { insert, read } = renderPpt();
    say('把这一页的数据做成图表');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '响应时间缩短' });
    expect(read).toHaveBeenCalledWith('selected');
    const [message] = await sentMessages();
    expect(within(message).getByText('选中的第 1 页')).toBeInTheDocument();
    const sent = JSON.parse(lastUserText(reply.mock.calls[0][1]));
    expect(sent.materials[0].text).toContain('24 小时缩短至 8 小时');
    expect(
      within(card).getByText('数据从选中的第 1 页中整理，2 个数字都能在原文中找到。'),
    ).toBeInTheDocument();
    expect(within(card).getByText('插在第 1 页之后。')).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(insert.mock.calls[0][3]).toBe('demo-1');
    expect(await within(card).findByText('已在第 1 页后插入图表')).toBeInTheDocument();
  });

  it('draws a chart from a slide in that slide’s look, and any other in the default one', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(taken()).mockResolvedValueOnce(taken());
    // What this PowerPoint says of its theme, which the read of a slide leaves out.
    const details = vi.fn().mockResolvedValue({
      tables: [],
      colors: { accents: ['#7A3E9D', '#E0A030'], light: '#FFFFFF', dark: '#222222' },
    });
    const { insert } = renderPpt(details);
    say('把这一页的数据做成图表');
    let card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    expect(details).toHaveBeenCalledTimes(1);
    expect(details.mock.calls[0][1]).toEqual(['demo-1']);
    const first = () => card.querySelector('.chart-preview svg rect')!.getAttribute('fill');
    expect(first()).toBe('#7A3E9D');
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(vi.mocked(renderDeck).mock.calls[0][2]).toMatchObject({
      accent: '#7A3E9D',
      secondary: '#E0A030',
      font: 'Arial',
      ink: '#444444',
      footer: '',
    });

    say(REQUEST);
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    expect(details).toHaveBeenCalledTimes(1);
    expect(first()).toBe(DEFAULT_THEME.accent);
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(2));
    expect(vi.mocked(renderDeck).mock.calls[1][2]).toEqual(DEFAULT_THEME);
  });

  it('goes to the end when the slide it came from is gone', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(taken());
    const { insert, presentation } = renderPpt();
    say('把这一页的数据做成图表');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    vi.spyOn(presentation, 'prepareInsert').mockResolvedValue({
      slideIds: ['demo-2', 'demo-3'],
      size: { width: 960, height: 540 },
    });
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(insert.mock.calls[0][3]).toBeUndefined();
    expect(await within(card).findByText('已在末尾插入图表')).toBeInTheDocument();
  });

  it('takes figures from pasted prose', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(taken());
    const { read } = renderPpt();
    await paste(user, '一季度营收 10 万元，二季度 12 万元，三季度 15 万元。');
    say('做成柱形图');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    const sent = JSON.parse(lastUserText(reply.mock.calls[0][1]));
    expect(sent.materials.map((m: { name: string }) => m.name)).toEqual(['粘贴的文字']);
    expect(within(card).getByText(/^数据从粘贴的文字中整理/)).toBeInTheDocument();
    const [message] = await sentMessages();
    expect(within(message).getByText('粘贴的文字')).toBeInTheDocument();
    expect(read).not.toHaveBeenCalled();
  });

  it('takes figures from a document without a table, and names it on the slide', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(taken());
    renderPpt();
    await attach(user, new File(['营收：Q1 10，Q2 12，Q3 15'], '纪要.txt', { type: 'text/plain' }));
    await pin(user, '数据图表');
    say('');
    const card = await chartCard();
    expect(await within(card).findByText(/^数据从纪要\.txt中整理/)).toBeInTheDocument();
    expect(JSON.parse(lastUserText(reply.mock.calls[0][1])).materials[0].text).toContain('Q2 12');
    // A file is a source the audience could ask for.
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(renderDeck).toHaveBeenCalled());
    expect(drawn().slide.sources).toEqual(['chart-source']);
    expect(vi.mocked(renderDeck).mock.calls[0][1].materials[0].name).toBe('纪要.txt');
  });

  it('names the figures the text does not have, and still inserts', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      taken({
        rows: [
          ['Q1', 0.8],
          ['Q2', 12],
          ['合计', 37],
        ],
      }),
    );
    const { insert } = renderPpt();
    say(REQUEST);
    const card = await chartCard();
    const warning = await within(card).findByText(
      '请核对：0.8、37 没有在原文中找到，可能经过换算或合计。',
    );
    expect(warning).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '插入可编辑图表' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
  });

  it('is stuck, with what to do, when the model finds nothing to chart', async () => {
    reply.mockResolvedValueOnce('{"none":"这一页只有标题。"}');
    renderPpt();
    say('把这一页的数据做成图表');
    const card = await chartCard();
    expect(await within(card).findByRole('alert')).toHaveTextContent(
      /没有找到可以展示的数据：这一页只有标题。.*Q1 10/s,
    );
    expect(within(card).getByRole('button', { name: '重试' })).toBeEnabled();
    expect(within(card).queryByRole('table')).toBeNull();
    expect(within(card).queryByRole('button', { name: /^插入/ })).toBeNull();
  });

  it('changes the data by reply', async () => {
    reply.mockResolvedValueOnce(taken()).mockResolvedValueOnce(
      taken({
        title: '全年营收',
        type: 'line',
        rows: [
          ['Q1', 10],
          ['Q2', 12],
          ['Q3', 15],
          ['Q4', 18],
        ],
      }),
    );
    renderPpt();
    say(REQUEST);
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    say('再加上 Q4 18，换成折线图');
    expect(await within(card).findByRole('heading', { name: '全年营收' })).toBeInTheDocument();
    // The reply goes with the data as it stands, and its own figure is one the person gave.
    expect(lastUserText(reply.mock.calls[1][1])).toContain('再加上 Q4 18');
    expect(JSON.stringify(reply.mock.calls[1][1])).toContain('[\\\"Q3\\\",15]');
    expect(within(card).getByText('折线图', { selector: '.result-count' })).toBeInTheDocument();
    expect(rowsOf(card)[4]).toEqual(['Q4', '18']);
    expect(within(card).getByText(/4 个数字都能在原文中找到/)).toBeInTheDocument();
  });

  it('follows data corrected by hand, and a reply works on it', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(taken()).mockResolvedValueOnce(
      taken({
        type: 'bar',
        rows: [
          ['Q1', 10],
          ['Q2', 13],
          ['Q3', 15],
        ],
      }),
    );
    renderPpt();
    say(REQUEST);
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    await user.click(within(card).getByRole('button', { name: '修改数据' }));
    const data = within(card).getByRole('textbox', { name: '图表数据' });
    expect(data).toHaveFocus();
    expect(data).toHaveValue('季度\t营收\nQ1\t10\nQ2\t12\nQ3\t15');
    // Half-typed data says what is wrong and keeps the field and its caret.
    fireEvent.change(data, { target: { value: '季度\t营收\nQ1\t10\nQ2\t1x' } });
    expect(within(card).getByText(/「营收」不是数值/)).toBeInTheDocument();
    expect(data).toHaveFocus();
    fireEvent.change(data, { target: { value: '季度\t营收\nQ1\t10\nQ2\t13\nQ3\t15' } });
    await user.click(within(card).getByRole('button', { name: '完成' }));
    expect(rowsOf(card)[2]).toEqual(['Q2', '13']);
    // The person's own figure is not one to check.
    expect(within(card).queryByText(/没有在原文中找到/)).toBeNull();
    say('换成条形图');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(JSON.stringify(reply.mock.calls[1][1])).toContain('[\\\"Q2\\\",13]');
    expect(await within(card).findByText('条形图', { selector: '.result-count' })).toBeVisible();
    expect(within(card).queryByText(/没有在原文中找到/)).toBeNull();
  });

  it('follows a column taken away or added by hand', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      taken({
        headers: ['季度', '直营', '加盟'],
        rows: [
          ['Q1', 10, 8],
          ['Q2', 12, 9],
        ],
      }),
    );
    renderPpt();
    say('直营 Q1 10、Q2 12，加盟 Q1 8、Q2 9，做成柱形图');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    const edit = async (value: string) => {
      await user.click(within(card).getByRole('button', { name: '修改数据' }));
      fireEvent.change(within(card).getByRole('textbox', { name: '图表数据' }), {
        target: { value },
      });
      await user.click(within(card).getByRole('button', { name: '完成' }));
    };
    await edit('季度\t直营\nQ1\t10\nQ2\t12');
    expect(rowsOf(card)[0]).toEqual(['季度', '直营']);
    await edit('季度\t直营\t加盟\t线上\nQ1\t10\t8\t3\nQ2\t12\t9\t4');
    expect(rowsOf(card)[0]).toEqual(['季度', '直营', '加盟', '线上']);
    // A column left out in the settings stays out while the rows are put right.
    await user.click(within(card).getByText('图表设置'));
    await user.click(within(card).getByRole('checkbox', { name: '加盟' }));
    await edit('季度\t直营\t加盟\t线上\nQ1\t11\t8\t3\nQ2\t12\t9\t4');
    expect(rowsOf(card).slice(0, 2)).toEqual([
      ['季度', '直营', '线上'],
      ['Q1', '11', '3'],
    ]);
  });

  it('gives a reply the columns the chart shows, not one left out in the settings', async () => {
    const user = userEvent.setup();
    const both = {
      headers: ['季度', '直营', '加盟'],
      rows: [
        ['Q1', 10, 8],
        ['Q2', 12, 9],
      ],
    };
    reply.mockResolvedValueOnce(taken(both)).mockResolvedValueOnce(
      taken({
        type: 'bar',
        headers: ['季度', '直营'],
        rows: [
          ['Q1', 10],
          ['Q2', 12],
        ],
      }),
    );
    renderPpt();
    say('直营 Q1 10、Q2 12，加盟 Q1 8、Q2 9，做成柱形图');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '前三季度营收' });
    await user.click(within(card).getByText('图表设置'));
    await user.click(within(card).getByRole('checkbox', { name: '加盟' }));
    say('换成条形图');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    const sent = JSON.stringify(reply.mock.calls[1][1]);
    expect(sent).toContain('[\\\"Q1\\\",10]');
    expect(sent).not.toContain('[\\\"Q1\\\",10,8]');
    expect(await within(card).findByText('条形图', { selector: '.result-count' })).toBeVisible();
    expect(rowsOf(card)[0]).toEqual(['季度', '直营']);
  });

  it('makes a table slide instead', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      taken({
        type: 'table',
        title: '三个方案对比',
        unit: '',
        headers: ['方案', '价格', '周期'],
        rows: [
          ['A', '10 万', '两周'],
          ['B', '15 万', '一个月'],
        ],
      }),
    );
    const { insert } = renderPpt();
    say('把方案 A 10 万、两周，方案 B 15 万、一个月做成表格');
    const card = await screen.findByRole('region', { name: '表格' });
    expect(await within(card).findByRole('heading', { name: '三个方案对比' })).toBeInTheDocument();
    expect(within(card).getByText('2 行', { selector: '.result-count' })).toBeInTheDocument();
    expect(rowsOf(card)[1]).toEqual(['A', '10 万', '两周']);
    await user.click(within(card).getByRole('button', { name: '插入可编辑表格' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(drawn().slide).toMatchObject({ layout: 'table', title: '三个方案对比' });
    expect(drawn().slide.chart).toBeUndefined();
    expect(await within(card).findByText('已在末尾插入表格')).toBeInTheDocument();
  });

  it('says it all in English too', async () => {
    act(() => setUiLanguage('en'));
    reply.mockResolvedValueOnce(
      taken({
        title: 'Revenue',
        reason: 'Columns compare the quarters',
        unit: '$M',
        headers: ['Quarter', 'Revenue'],
      }),
    );
    renderPpt();
    fireEvent.change(screen.getByRole('textbox', { name: 'Your request' }), {
      target: { value: 'Chart revenue: Q1 $10M, Q2 $12M, Q3 $15M' },
    });
    fireEvent.keyDown(screen.getByRole('textbox', { name: 'Your request' }), { key: 'Enter' });
    const card = await screen.findByRole('region', { name: 'Chart' });
    expect(
      await within(card).findByText('Taken from your request. All 3 figures are in the text.'),
    ).toBeInTheDocument();
    expect(card.textContent).not.toMatch(/[\u4e00-\u9fff]/);
  });
});

describe('a chart from a supplied table', () => {
  it('starts from the columns that make a chart', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(
      JSON.stringify({ type: 'column', title: '门店营收', reason: '比较' }),
    );
    renderPpt();
    // The second column holds names, not numbers.
    await paste(user, '门店,负责人,营收\nA 店,王,10\nB 店,李,12');
    say('做成柱形图');
    const card = await chartCard();
    expect(await within(card).findByRole('heading', { name: '门店营收' })).toBeInTheDocument();
    expect(rowsOf(card)).toEqual([
      ['门店', '营收'],
      ['A 店', '10'],
      ['B 店', '12'],
    ]);
  });

  it('keeps its settings while a number in them is being typed', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(trend);
    renderPpt();
    await paste(user, 'Month,Sales\nJan,120\nFeb,150\nMar,90');
    say('用折线图看趋势');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '销售趋势' });
    await user.click(within(card).getByText('图表设置'));
    const rows = within(card).getByLabelText('最多纳入行数');
    await user.clear(rows);
    // It says what is wrong once, and the field is still there to finish typing in.
    expect(within(card).getAllByText(/^起始行请输入/)).toHaveLength(1);
    expect(rows).toHaveFocus();
    await user.type(rows, '2');
    expect(within(card).queryByText(/^起始行请输入/)).toBeNull();
    expect(within(card).getByRole('heading', { name: '销售趋势' })).toBeInTheDocument();
    expect(rows).toBeVisible();
  });

  it('takes a reply after its settings were changed by hand', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce(trend)
      .mockResolvedValueOnce(JSON.stringify({ type: 'bar', title: '前两月', reason: '比较' }));
    renderPpt();
    await paste(user, 'Month,Sales\nJan,120\nFeb,150\nMar,90');
    say('用折线图看趋势');
    const card = await chartCard();
    await within(card).findByRole('heading', { name: '销售趋势' });
    await user.click(within(card).getByText('图表设置'));
    fireEvent.change(within(card).getByLabelText('最多纳入行数'), { target: { value: '2' } });
    say('换成条形图');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(await within(card).findByRole('heading', { name: '前两月' })).toBeInTheDocument();
    expect(JSON.stringify(reply.mock.calls[1][1])).not.toContain('Mar');
  });
});
