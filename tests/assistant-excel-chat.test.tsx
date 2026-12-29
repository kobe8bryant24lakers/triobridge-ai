import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete, ModelError } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import type { MemoryWorkbook } from '../src/workbook/memory';
import { shown } from './helpers/book';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  localStorage.clear();
  reply.mockReset();
});

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const withModel: ProfileState = { profiles: [profile], activeId: profile.id };

function renderExcel({ auto = false, profiles = withModel } = {}) {
  if (auto) localStorage.setItem('triobridge.edit-mode.v1', 'auto');
  const bridge = createDemoBridge('excel', vi.fn());
  const book = bridge.workbook as MemoryWorkbook;
  render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { book, user: userEvent.setup() };
}
const box = () => screen.getByRole('textbox', { name: /^(输入要求|Your request)$/ });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const answer = (value: object) => reply.mockResolvedValueOnce(JSON.stringify(value));
const answers = () => screen.getAllByRole('region', { name: /^(回答|Answer)$/ });
const latest = () => answers().slice(-1)[0];
const idle = () => waitFor(() => expect(latest()).toHaveAttribute('aria-busy', 'false'));
const button = (name: string | RegExp) => within(latest()).queryByRole('button', { name });
const asked = (call: number): ChatMessage[] => reply.mock.calls[call][1];
const said = (call: number) => String(asked(call).slice(-1)[0].content);
const total = { op: 'column', table: '销售汇总', name: '合计', formula: '=SUM(B2:D2)' };
const chart = { op: 'chart', data: '销售汇总', values: ['合计'], title: '各月合计' };

describe('Excel’s conversation', () => {
  it('begins with what can be asked, and nothing has to be chosen first', async () => {
    const { user } = renderExcel();
    expect(screen.getByText('要对这个工作簿做什么？')).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', '例如：加一列毛利率，并画一张柱形图');
    answer({
      say: '整理好了。',
      changes: [
        { op: 'clean', range: '订单' },
        { op: 'dedupe', table: '订单' },
      ],
    });
    await user.click(screen.getByRole('button', { name: '整理这张表' }));
    expect(await screen.findByText('整理好了。')).toBeInTheDocument();
    expect(said(0)).toContain('整理这张表：统一写法');
    expect(said(0)).toContain('TEXT, NO DATE: A3 "2026/2/11"');
    expect(asked(0)[0].content).toContain('inside Excel');
  });

  it('lists changes with what they do to the cells, and applies those that are ticked', async () => {
    answer({
      think: '每个月只有分区域的数字。',
      say: '加了一列合计，并画了图。',
      changes: [total, chart, { op: 'set', range: '销售汇总!A2', value: '一月' }],
    });
    const { book, user } = renderExcel();
    say('加一列合计，画一张柱形图，“1月”改成“一月”');
    const proposal = await screen.findByRole('group', { name: '准备这样改' });
    expect(within(latest()).getByRole('button', { name: /^思考过程/ })).toBeInTheDocument();
    const lines = within(proposal).getAllByRole('checkbox');
    expect(lines.map((line) => line.closest('label')!.textContent)).toEqual([
      '销售汇总!E1:E5：新增一列“合计”，=SUM(B2:D2)',
      '销售汇总!A2：写入 1 格',
      '销售汇总：柱形图“各月合计”',
    ]);
    const [column, cell] = within(proposal).getAllByRole('listitem');
    await user.click(within(column).getByText('查看改动'));
    expect(within(column).getByText('306', { selector: 'ins' })).toBeVisible();
    await user.click(within(cell).getByText('查看改动'));
    expect(within(cell).getByText('1月', { selector: 'del' })).toBeVisible();
    expect(book.log).toEqual([]);
    await user.click(lines[1]);
    await user.click(button('应用 2 项改动')!);
    await idle();
    expect(shown(book, 'A2:E2')).toEqual([['1月', 128, 96, 82, 306]]);
    expect(book.info().sheets[0].charts).toMatchObject([{ title: '各月合计' }]);
    await user.click(within(latest()).getAllByRole('button', { name: '去看单元格' })[0]);
    await waitFor(() => expect(book.selected).toEqual(['E1:E5']));
    await user.click(button('撤销')!);
    expect(await screen.findByText('已撤销，工作簿和之前一样。')).toBeInTheDocument();
    expect(shown(book, 'E1:E5').flat()).toEqual([null, null, null, null, null]);
    expect(book.info().sheets[0].charts).toEqual([]);
  });

  it('says of an answer that a later one took its place', async () => {
    const summary = { op: 'summarize', from: '销售汇总', by: '月份', show: 'sum 华东', to: '按月' };
    localStorage.setItem('triobridge.edit-mode.v1', 'auto');
    answer({ say: '汇总好了。', changes: [summary] });
    const { user } = renderExcel();
    say('按月汇总');
    await screen.findByText('汇总好了。');
    await idle();
    answer({ say: '只有两个月了。', changes: [{ ...summary, where: '华东 > 150' }] });
    say('只看超过 150 的');
    await screen.findByText('只有两个月了。');
    await idle();
    expect(screen.getByText('后面的要求换掉了这些内容。')).toBeInTheDocument();
    expect(within(latest()).getByText('换掉上一次要求做的内容')).toBeInTheDocument();
    await user.click(button('撤销')!);
    expect(await screen.findByText('已撤销，工作簿和之前一样。')).toBeInTheDocument();
    expect(screen.queryByText('后面的要求换掉了这些内容。')).not.toBeInTheDocument();
  });

  it('shows what the eye can’t tell apart', async () => {
    const { book, user } = renderExcel();
    book.type('F1', "'编号");
    book.type('F2', "'24");
    book.type('F3', 7);
    book.type('F4', 9);
    book.type('F5', '东 ');
    answer({
      say: '整理好了。',
      changes: [
        { op: 'set', range: 'F2', value: 24 },
        { op: 'set', range: 'F5', value: '东' },
      ],
    });
    say('整理 F 列');
    const [number, spaces] = await screen.findAllByText('查看改动');
    await user.click(number);
    expect(screen.getByText('24（文字）', { selector: 'del' })).toBeVisible();
    await user.click(spaces);
    expect(screen.getByText('东␣', { selector: 'del' })).toBeVisible();
  });

  it('makes them at once in Auto-edit, and goes on from there', async () => {
    answer({ say: '画好了。', changes: [{ ...chart, values: ['华东'], title: '华东' }] });
    const { book } = renderExcel({ auto: true });
    say('画出华东的数字');
    expect(await screen.findByText('画好了。')).toBeInTheDocument();
    await idle();
    expect(book.info().sheets[0].charts).toMatchObject([{ type: 'column', title: '华东' }]);
    expect(within(latest()).getByText('销售汇总：柱形图“华东”')).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', '继续说要改什么，或提问');
    answer({ say: '换成折线图了。', changes: [{ op: 'chart', name: '华东', type: 'line' }] });
    say('改成折线图');
    expect(await screen.findByText('换成折线图了。')).toBeInTheDocument();
    await idle();
    expect(said(1)).toContain('LAST CHANGED\nthe chart “华东” on 销售汇总');
    expect(book.info().sheets[0].charts).toMatchObject([{ type: 'line' }]);
    // Only the last one can be taken back first.
    expect(within(answers()[0]).queryByRole('button', { name: '撤销' })).toBeNull();
    say('撤销');
    await waitFor(() => expect(book.info().sheets[0].charts).toMatchObject([{ type: 'column' }]));
    expect(reply).toHaveBeenCalledTimes(2);
  });

  it('answers with cells that can be pressed', async () => {
    answer({ say: '华东最高，**468**（销售汇总!B5），公式是 `=SUM(B2:B4)`。', changes: [] });
    const { book, user } = renderExcel();
    say('哪个区域最高？');
    const cell = await screen.findByRole('button', { name: '销售汇总!B5' });
    // A formula is one, and not three cells.
    expect(screen.queryByRole('button', { name: 'B2:B4' })).toBeNull();
    await user.click(cell);
    await waitFor(() => expect(book.selected).toEqual(['B5']));
  });

  it('says why it asks in Auto-edit, too', async () => {
    answer({ say: '删掉了。', changes: [{ op: 'delete', sheet: '订单' }] });
    const { book, user } = renderExcel({ auto: true });
    say('删掉订单表');
    expect(await screen.findByRole('group', { name: '要这样改吗？' })).toBeInTheDocument();
    expect(within(latest()).getByText(/删除“订单”之后无法撤销/)).toBeInTheDocument();
    expect(button('应用，以后不再问')).toBeNull();
    await user.click(button('应用 1 项改动')!);
    await waitFor(() => expect(book.info().sheets).toHaveLength(1));
    await idle();
    expect(button('撤销')).toBeNull();
  });

  it('asks before one label becomes another, in either language', async () => {
    const map = { op: 'clean', range: '订单!区域', map: { 华南: '华东', 华北: '华东' } };
    const wrong = { say: '统一了。', changes: [map] };
    answer(wrong);
    answer(wrong);
    const { book, user } = renderExcel({ auto: true });
    say('区域的写法统一一下');
    const why = await screen.findByText(
      /这样会把 2 格“华南”改成“华东”，另有 1 种内容也会并到别的里。它们看起来不是同一个意思，所以还没有改/,
    );
    expect(book.log).toEqual([]);
    act(() => setUiLanguage('en'));
    expect(why).toHaveTextContent(
      'This would turn 2 cells with “华南” into “华东”, and 1 other label into another. They don’t look like the same thing, so nothing was changed yet.',
    );
    await user.click(button(/^Thought process/)!);
    expect(
      within(latest()).getByText('Thought again: it would turn one label into another'),
    ).toBeInTheDocument();
  });
});

describe('what goes along with a request in Excel', () => {
  it('can be nothing but the selected cells', async () => {
    const { book, user } = renderExcel();
    book.selected = ['A1:B3'];
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitemcheckbox', { name: /只看选中的单元格/ }));
    expect(screen.getByText('只看选中的单元格')).toBeInTheDocument();
    answer({ say: '两个月都在增长。', changes: [] });
    say('有什么变化？');
    expect(await screen.findByText('两个月都在增长。')).toBeInTheDocument();
    expect(said(0)).toContain('销售汇总!A1:B3. Only these cells may be seen and changed');
    expect(said(0)).not.toMatch(/华南|订单|184/);
    expect(screen.getByText(/只看选中的 A1:B3/)).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '看整个工作簿' }));
    expect(screen.queryByRole('button', { name: '看整个工作簿' })).toBeNull();
  });

  it('can be pasted text and files', async () => {
    const { user } = renderExcel();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    const items = screen.getAllByRole('menuitem').map((item) => item.textContent);
    expect(items).toEqual(['参考文件…', '粘贴文字', '写公式…', '新建表格…']);
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    fireEvent.change(screen.getByRole('textbox', { name: '参考内容' }), {
      target: { value: '目标：华东 500，华南 400' },
    });
    answer({ say: '加上了目标。', changes: [] });
    say('加上目标');
    await screen.findByText('加上了目标。');
    expect(said(0)).toContain('ATTACHED FILES');
    expect(said(0)).toContain('华东 500');
  });

  it('still has a formula and a table of their own', async () => {
    const { book, user } = renderExcel();
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '写公式…' }));
    expect(screen.getByRole('button', { name: '不用「写公式」' })).toBeInTheDocument();
    reply.mockResolvedValueOnce('=AVERAGE(B2:B4)');
    say('华东的平均');
    const card = await screen.findByRole('region', { name: '公式' });
    await user.click(within(card).getByRole('button', { name: /^写入/ }));
    await waitFor(() => expect(shown(book, 'B6')).toEqual([[156]]));
  });
});

describe('when a request in Excel fails', () => {
  it('says so, and goes on from there', async () => {
    reply.mockRejectedValueOnce(new ModelError('连接失败', 'network'));
    const { user } = renderExcel();
    say('加一列合计');
    const again = await screen.findByRole('button', { name: '重试' });
    answer({ say: '加好了。', changes: [total] });
    await user.click(again);
    expect(await screen.findByText('加好了。')).toBeInTheDocument();
    expect(await screen.findByRole('group', { name: '准备这样改' })).toBeInTheDocument();
  });

  it('has a fixed answer in the demo without a model', async () => {
    const { book } = renderExcel({ auto: true, profiles: { profiles: [], activeId: '' } });
    say('加一列合计并画图');
    expect(await screen.findByText(/我加了一列各月合计/)).toBeInTheDocument();
    await idle();
    expect(shown(book, 'E1:E5').flat()).toEqual(['合计', 306, 358, 430, 1094]);
    say('哪个区域最高？');
    expect(await screen.findByRole('button', { name: '销售汇总!B5' })).toBeInTheDocument();
  });
});
