import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { strFromU8, unzipSync } from 'fflate';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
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

function renderPpt() {
  const bridge = createDemoBridge('powerpoint', vi.fn());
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
  return { insert };
}
function say(text: string) {
  const box = screen.getByRole('textbox', { name: '输入要求' });
  fireEvent.change(box, { target: { value: text } });
  fireEvent.keyDown(box, { key: 'Enter' });
}
const request = (messages: ChatMessage[]) =>
  JSON.parse(String(messages.filter((message) => message.role === 'user').slice(-1)[0].content));

const revenue = (last = 15) => ({
  id: 'text-1',
  name: '前三季度营收',
  headers: ['季度', '营收（万元）'],
  rows: [
    ['Q1', 10],
    ['Q2', 12],
    ['Q3', last],
  ],
});
const plan = (last?: number) =>
  JSON.stringify({
    title: '咖啡店经营汇报',
    slides: [
      { title: '营收连续增长', layout: 'cover', points: [], sources: [] },
      { title: '第三季度最高', layout: 'chart', points: [], tableId: 'text-1', sources: [] },
      { title: '下季度重点', layout: 'closing', points: [], sources: [] },
    ],
    tables: [revenue(last)],
  });
const deck = (middle: object, extra: object = {}) =>
  JSON.stringify({
    title: '咖啡店经营汇报',
    slides: [
      { title: '营收连续增长', layout: 'cover', subtitle: '季度汇报', notes: '开场', sources: [] },
      { title: '第三季度最高', notes: '讲解', sources: [], ...middle },
      { title: '下季度重点', layout: 'closing', subtitle: '谢谢', notes: '结束', sources: [] },
    ],
    ...extra,
  });
const chart = {
  layout: 'chart',
  chart: { type: 'column', tableId: 'text-1', category: 0, series: [1], unit: '万元' },
};
const REQUEST = '做一份 3 页的咖啡店经营汇报，用柱形图展示前三季度营收：10、12、15 万元';
/** The inserted deck's files, and its one chart, whatever number the writer gave it. */
function written(base64: string) {
  const files = unzipSync(Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)));
  const name = Object.keys(files).find((file) => /^ppt\/charts\/chart\d+\.xml$/.test(file));
  return { files, chart: name ? strFromU8(files[name]) : '' };
}
const planCard = () => screen.findByRole('region', { name: '页面规划' });
const deckCard = () => screen.findByRole('region', { name: '演示稿' });

describe('a deck that charts figures from text', () => {
  it('takes them from the request into the file', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(plan()).mockResolvedValueOnce(deck(chart));
    const { insert } = renderPpt();
    pickTool('做一份 PPT');
    say(REQUEST);
    const card = await planCard();
    // The plan's row names the data, and opens to it: the figures can be checked before a build.
    const row = await within(card).findByRole('button', { name: /^第 2 页 第三季度最高/ });
    expect(row).toHaveTextContent('数据图表 · 文字中的数据 · 前三季度营收');
    await user.click(row);
    expect(
      within(card)
        .getAllByRole('row')
        .map((line) => Array.from(line.children, (cell) => cell.textContent)),
    ).toEqual([
      ['季度', '营收（万元）'],
      ['Q1', '10'],
      ['Q2', '12'],
      ['Q3', '15'],
    ]);
    expect(within(card).getByText('3 个数字都能在原文中找到。')).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '按规划生成 3 页' }));
    const built = await deckCard();
    expect(request(reply.mock.calls[1][1]).materials[0].tables[0].rows[2]).toEqual(['Q3', 15]);
    await user.click(await within(built).findByRole('button', { name: '插入当前演示稿末尾' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    const { files, chart: xml } = written(insert.mock.calls[0][0]);
    for (const value of ['10', '12', '15']) expect(xml).toContain(`<c:v>${value}</c:v>`);
    // Native: its own workbook opens behind 编辑数据.
    expect(Object.keys(files).some((name) => /embeddings\/.*\.xlsx$/.test(name))).toBe(true);
    // The audience isn't told that the figures came from a request.
    expect(strFromU8(files['ppt/slides/slide2.xml'])).not.toContain('文字中的数据');
  });

  it('names a figure the request does not have, on the plan and in the deck’s review', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce(plan(18)).mockResolvedValueOnce(deck(chart));
    renderPpt();
    pickTool('做一份 PPT');
    say(REQUEST);
    const card = await planCard();
    const row = await within(card).findByRole('button', { name: /^第 2 页 第三季度最高/ });
    // The closed row says so too, and nothing stops the build.
    expect(row).toHaveTextContent('请核对：18 没有在原文中找到');
    await user.click(row);
    expect(
      within(card).getByText('请核对：18 没有在原文中找到，可能经过换算或合计。'),
    ).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '按规划生成 3 页' }));
    const built = await deckCard();
    await user.click(await within(built).findByRole('button', { name: '检查' }));
    expect(within(built).getByText(/核对 18：没有在原文中找到/)).toBeInTheDocument();
  });

  it('takes figures a reply brings to the plan', async () => {
    const user = userEvent.setup();
    const words = JSON.parse(plan());
    delete words.tables;
    words.slides[1] = { title: '第三季度最高', layout: 'bullets', points: ['增长'], sources: [] };
    reply.mockResolvedValueOnce(JSON.stringify(words)).mockResolvedValueOnce(plan());
    renderPpt();
    pickTool('做一份 PPT');
    say('做一份 3 页的咖啡店经营汇报');
    const card = await planCard();
    await within(card).findByRole('button', { name: /^第 2 页 第三季度最高/ });
    say('第 2 页改成柱形图：Q1 10、Q2 12、Q3 15');
    const row = await within(card).findByRole('button', { name: /数据图表 · 文字中的数据/ });
    expect(String(reply.mock.calls[1][1][0].content)).toContain('"tables"');
    await user.click(row);
    expect(within(card).getByText('3 个数字都能在原文中找到。')).toBeInTheDocument();
  });

  it('takes figures a reply brings to the deck', async () => {
    const user = userEvent.setup();
    const words = JSON.parse(plan());
    delete words.tables;
    words.slides[1] = { title: '第三季度最高', layout: 'bullets', points: ['增长'], sources: [] };
    reply
      .mockResolvedValueOnce(JSON.stringify(words))
      .mockResolvedValueOnce(deck({ layout: 'bullets', bullets: ['增长'] }))
      .mockResolvedValueOnce(
        deck(
          { ...chart, chart: { ...chart.chart, tableId: 'q' } },
          { tables: [{ ...revenue(), id: 'q' }] },
        ),
      );
    const { insert } = renderPpt();
    pickTool('做一份 PPT');
    say('做一份 3 页的咖啡店经营汇报');
    const card = await planCard();
    await user.click(await within(card).findByRole('button', { name: '按规划生成 3 页' }));
    const built = await deckCard();
    await within(built).findByRole('button', { name: '插入当前演示稿末尾' });
    say('第 2 页换成柱形图：Q1 10、Q2 12、Q3 15');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(3));
    await user.click(await within(built).findByRole('button', { name: '插入当前演示稿末尾' }));
    await waitFor(() => expect(insert).toHaveBeenCalledTimes(1));
    expect(written(insert.mock.calls[0][0]).chart).toContain('<c:v>12</c:v>');
  });
});
