import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge, SelectionSnapshot, WritePlan } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
stubDialogMethods();

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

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

const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const findCard = (name: string) => screen.findByRole('region', { name });
const thread = () => screen.getByRole('log', { name: '对话记录' });
// With a result live the box refines it; these tests start a new request instead.
/** From the default after a result: 修改结果, or 追问 after an answer. */
async function chooseAuto() {
  await userEvent.click(screen.getByRole('button', { name: /^操作：(修改结果|追问)$/ }));
  await userEvent.click(screen.getByRole('menuitemradio', { name: '自动' }));
}
const CHANGED = '目标内容或选区在读取后已经变化。请重新选中内容后再发送。';

// Word in Office: the selection can be replaced, and each write is a stub.
function officeWord(commit: WritePlan['commit'], dispose = vi.fn(async () => {})) {
  const snapshot: SelectionSnapshot = {
    text: '原来的文字',
    label: 'Word · 选区',
    replace: vi.fn(async () => {}),
    dispose,
  };
  const bridge: HostBridge = {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn(async () => snapshot),
    prepareWrite: vi.fn(async () => ({ label: '替换选区', before: snapshot.text, commit })),
  };
  return { bridge, snapshot };
}

// Excel in Office: a formula goes to E2, and its plan is the test's to shape.
function officeExcel(plan: Partial<WritePlan> = {}) {
  const commit = vi.fn(async (_text: string, _choice?: string) => {});
  const bridge: HostBridge = {
    host: 'excel',
    mode: 'office',
    capabilities: {
      read: true,
      replace: false,
      insert: false,
      formula: true,
      slides: false,
      table: true,
    },
    formulaTarget: async () => ({
      address: 'Sheet1!E2',
      worksheetId: 'w1',
      context: '{"target":"E2","table":"A1:E5"}',
      label: 'Sheet1!E2 · 表格 A1:E5',
    }),
    readSelection: vi.fn(async () => ({ text: '[[1]]', label: 'Sheet1!A1' })),
    prepareWrite: vi.fn(async () => ({ label: '写入 Sheet1!E2', before: '', commit, ...plan })),
  };
  return { bridge, commit };
}

describe('applying a result', () => {
  it('starter rewrite writes in two clicks', async () => {
    const user = userEvent.setup();
    const onWrite = vi.fn();
    renderAssistant(createDemoBridge('word', onWrite));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(onWrite).toHaveBeenCalledTimes(1));
    expect(onWrite).toHaveBeenCalledWith(expect.stringContaining('团队在客户服务'));
    expect(screen.queryByRole('dialog')).not.toBeInTheDocument();
    expect(within(card).getByText('已替换选区')).toBeInTheDocument();
    expect(within(card).getByText('演示文档，真实文件未动')).toBeInTheDocument();
    expect(within(card).queryByRole('button', { name: '替换选区' })).not.toBeInTheDocument();
  });

  it('writes the reviewed text and then lets go of the selection', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('改好的文字');
    const commit = vi.fn(async () => {});
    const dispose = vi.fn(async () => {});
    const { bridge, snapshot } = officeWord(commit, dispose);
    renderAssistant(bridge, withModel);
    say('更正式一些');
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('改好的文字'));
    expect(bridge.prepareWrite).toHaveBeenCalledWith('replace', snapshot, '改好的文字');
    expect(dispose).toHaveBeenCalledTimes(1);
    expect(within(card).getByText('可用 Office 撤销')).toBeInTheDocument();
  });

  it('writes a formula into an empty cell without asking', async () => {
    const user = userEvent.setup();
    const onWrite = vi.fn();
    renderAssistant(createDemoBridge('excel', onWrite));
    say('用公式计算合计');
    const card = await findCard('公式');
    await user.click(within(card).getByRole('button', { name: '写入 销售汇总!B6' }));
    await waitFor(() => expect(onWrite).toHaveBeenCalledTimes(1));
    expect(screen.queryByRole('dialog')).not.toBeInTheDocument();
    expect(within(card).getByText('已写入 销售汇总!B6')).toBeInTheDocument();
  });

  it('asks before a formula replaces what its cell holds', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('=SUM(A2:D2)');
    const { bridge, commit } = officeExcel({ before: '=1', overwrites: true });
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    await user.click(within(card).getByRole('button', { name: '写入 Sheet1!E2' }));
    const dialog = await screen.findByRole('dialog', { name: '写入公式？' });
    expect(commit).not.toHaveBeenCalled();
    await user.click(within(dialog).getByRole('button', { name: '确认写入' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('=SUM(A2:D2)'));
    expect(screen.queryByRole('dialog')).not.toBeInTheDocument();
    expect(within(card).getByText('已写入 Sheet1!E2')).toBeInTheDocument();
  });

  it('the main button writes only the target cell, even where the column could be filled', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('=SUM(A2:D2)');
    const { bridge, commit } = officeExcel({
      choices: [
        { id: 'cell', label: '只写入 E2' },
        { id: 'column', label: '填充 E2:E5（4 行）' },
      ],
    });
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    await user.click(within(card).getByRole('button', { name: '写入 Sheet1!E2' }));
    await waitFor(() => expect(commit).toHaveBeenCalledTimes(1));
    expect(commit.mock.calls[0]).toEqual(['=SUM(A2:D2)']);
    expect(screen.queryByRole('dialog')).not.toBeInTheDocument();
  });

  it('填充到下方… opens the dialog with the column choice checked', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('=SUM(A2:D2)');
    const { bridge, commit } = officeExcel({
      choices: [
        { id: 'cell', label: '只写入 E2' },
        { id: 'column', label: '填充 E2:E5（4 行）' },
      ],
    });
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    await user.click(within(card).getByRole('button', { name: '更多写入方式' }));
    await user.click(screen.getByRole('menuitem', { name: '填充到下方…' }));
    const dialog = await screen.findByRole('dialog', { name: '写入公式？' });
    expect(within(dialog).getByRole('radio', { name: '填充 E2:E5（4 行）' })).toBeChecked();
    await user.click(within(dialog).getByRole('button', { name: '确认写入' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('=SUM(A2:D2)', 'column'));
  });

  it('creates a new sheet without asking', async () => {
    const user = userEvent.setup();
    const onWrite = vi.fn();
    renderAssistant(createDemoBridge('excel', onWrite));
    say('新建一个项目跟踪表');
    const card = await findCard('新工作表');
    await user.click(within(card).getByRole('button', { name: '创建新工作表' }));
    await waitFor(() => expect(onWrite).toHaveBeenCalledTimes(1));
    expect(screen.queryByRole('dialog')).not.toBeInTheDocument();
    expect(within(card).getByText(/^已新建工作表「.+」$/)).toBeInTheDocument();
  });

  it('keeps the card live when the selection changed', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('改好的文字');
    const { bridge } = officeWord(async () => {
      throw new Error(CHANGED);
    });
    renderAssistant(bridge, withModel);
    say('更正式一些');
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    expect(await within(card).findByRole('alert')).toHaveTextContent(
      '目标内容或选区在读取后已经变化',
    );
    expect(within(card).getByRole('button', { name: '替换选区' })).toBeEnabled();
    expect(within(card).queryByText('已替换选区')).not.toBeInTheDocument();
  });
});

describe('earlier runs stay in the thread', () => {
  it('discarding leaves the request and a summary of the unused result', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '放弃' }));
    expect(screen.queryByRole('region', { name: '草稿' })).not.toBeInTheDocument();
    expect(within(thread()).getByText('改写润色')).toBeInTheDocument();
    expect(within(thread()).getByText('草稿 · 未使用')).toBeInTheDocument();
    const show = within(thread()).getByRole('button', { name: '展开' });
    await user.click(show);
    expect(show).toHaveAttribute('aria-expanded', 'true');
    expect(within(thread()).getByRole('region', { name: '草稿 · 未使用' })).toHaveTextContent(
      '团队在客户服务',
    );
    await user.click(within(thread()).getByRole('button', { name: '收起' }));
    expect(within(thread()).queryByRole('region', { name: '草稿 · 未使用' })).toBeNull();
  });

  it('a new request freezes the live run as unused', async () => {
    renderAssistant(createDemoBridge('word', vi.fn()));
    say('更正式一些');
    await findCard('草稿');
    await chooseAuto();
    say('再短一点');
    expect(await within(thread()).findByText('草稿 · 未使用')).toBeInTheDocument();
    await waitFor(() => expect(screen.getAllByRole('region', { name: '草稿' })).toHaveLength(1));
  });

  it('a written result is summarized as written', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await within(card).findByText('已替换选区');
    say('再短一点');
    expect(await within(thread()).findByText('草稿 · 已写入')).toBeInTheDocument();
  });

  it('a copied answer is summarized as copied, and Copy works from the summary', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('excel', vi.fn()));
    say('哪个区域增长最快？');
    const card = await findCard('回答');
    await user.click(within(card).getByRole('button', { name: '复制' }));
    expect(await within(card).findByText('结果已复制。')).toBeInTheDocument();
    const copied = await navigator.clipboard.readText();
    expect(copied.length).toBeGreaterThan(0);
    await navigator.clipboard.writeText('');
    await chooseAuto();
    say('分析趋势');
    const summary = await within(thread()).findByRole('group', { name: '回答 · 已复制' });
    await user.click(within(summary).getByRole('button', { name: '复制' }));
    expect(await within(summary).findByRole('status')).toHaveTextContent('结果已复制。');
    expect(await navigator.clipboard.readText()).toBe(copied);
  });

  it('新对话 clears the thread and a new run starts fresh', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    await within(card).findByText('已替换选区');
    await user.click(screen.getByRole('button', { name: '新对话' }));
    expect(screen.queryByRole('log')).not.toBeInTheDocument();
    expect(box()).toHaveFocus();
    await user.click(screen.getByRole('button', { name: '提炼摘要' }));
    const next = await findCard('摘要');
    expect(within(next).queryByText('已替换选区')).not.toBeInTheDocument();
    expect(within(next).getByRole('button', { name: '替换选区' })).toBeEnabled();
  });
});

describe('Redo as', () => {
  it('sends the same words again as another task, from the live run only', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    say('更正式一些');
    await findCard('草稿');
    await user.click(within(thread()).getByRole('button', { name: '换成…' }));
    expect(screen.queryByRole('menuitem', { name: '换成 改写润色' })).not.toBeInTheDocument();
    await user.click(screen.getByRole('menuitem', { name: '换成 提炼摘要' }));
    expect(await findCard('摘要')).toBeInTheDocument();
    expect(within(thread()).getByText('提炼摘要')).toBeInTheDocument();
    expect(within(thread()).getAllByText('更正式一些')).toHaveLength(2);
    expect(within(thread()).getByText('草稿 · 未使用')).toBeInTheDocument();
    expect(within(thread()).getAllByRole('button', { name: '换成…' })).toHaveLength(1);
  });

  it('pins a task that needs words when the request had none', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    await findCard('草稿');
    await user.click(within(thread()).getByRole('button', { name: '换成…' }));
    await user.click(screen.getByRole('menuitem', { name: '换成 起草内容' }));
    expect(screen.getByRole('button', { name: '操作：起草内容' })).toBeInTheDocument();
    expect(box()).toHaveFocus();
    expect(screen.getByRole('region', { name: '草稿' })).toBeInTheDocument();
  });
});

describe('the write menu, edits and late writes', () => {
  const fill = {
    choices: [
      { id: 'cell', label: '只写入 E2' },
      { id: 'column', label: '填充 E2:E5（4 行）' },
    ],
  };
  const menuItems = () => screen.getAllByRole('menuitem').map((item) => item.textContent);

  it('offers the other ways to use a draft behind the arrow', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    expect(within(card).getByRole('button', { name: '替换选区' })).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '更多写入方式' }));
    expect(menuItems()).toEqual(['插入到光标处', '下载文本']);
  });

  it('an answer offers Copy first, and the download behind the arrow', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('excel', vi.fn()));
    say('哪个区域合计最高？');
    const card = await findCard('回答');
    expect(within(card).getByRole('button', { name: '复制' })).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '更多写入方式' }));
    expect(menuItems()).toEqual(['下载文本']);
  });

  it('返回检查 returns focus to the arrow the dialog was opened from', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('=SUM(A2:D2)');
    const { bridge, commit } = officeExcel(fill);
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    const arrow = within(card).getByRole('button', { name: '更多写入方式' });
    await user.click(arrow);
    await user.click(screen.getByRole('menuitem', { name: '填充到下方…' }));
    const dialog = await screen.findByRole('dialog', { name: '写入公式？' });
    await user.click(within(dialog).getByRole('button', { name: '返回检查' }));
    await waitFor(() => expect(arrow).toHaveFocus());
    expect(commit).not.toHaveBeenCalled();
  });

  it('a fill goes to the target read on Send, and the card says where it went', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('=SUM(A2:D2)');
    const commit = vi.fn(async () => ({ done: () => '已在 E2:E5 写入公式。' }));
    const { bridge } = officeExcel({ ...fill, commit });
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    await user.click(within(card).getByRole('button', { name: '更多写入方式' }));
    await user.click(screen.getByRole('menuitem', { name: '填充到下方…' }));
    const dialog = await screen.findByRole('dialog', { name: '写入公式？' });
    await user.click(within(dialog).getByRole('button', { name: '确认写入' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('=SUM(A2:D2)', 'column'));
    expect(vi.mocked(bridge.prepareWrite).mock.calls[0][3]).toMatchObject({
      address: 'Sheet1!E2',
    });
    expect(await within(card).findByText('已在 E2:E5 写入公式')).toBeInTheDocument();
  });

  it('writes the formula as edited', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('=C2/B2');
    const { bridge, commit } = officeExcel();
    renderAssistant(bridge, withModel);
    say('用公式计算合计');
    const card = await findCard('公式');
    await user.click(within(card).getByRole('button', { name: '编辑' }));
    fireEvent.change(within(card).getByLabelText('编辑结果'), {
      target: { value: '=IFERROR(C2/B2,0)' },
    });
    await user.click(within(card).getByRole('button', { name: '完成编辑' }));
    await user.click(within(card).getByRole('button', { name: '写入 Sheet1!E2' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('=IFERROR(C2/B2,0)'));
  });

  it("drops a table's dropdown or total that does not fit its rows, and keeps the rest", async () => {
    reply.mockResolvedValue(
      JSON.stringify({
        name: '任务进度',
        headers: ['任务', '状态', '收入', '工时'],
        formats: ['text', 'text', 'number', 'number'],
        rows: [
          ['A', '未开始', 100, 8],
          ['B', '待补充', '待补充', 6],
        ],
        totals: [null, null, 'sum', 'sum'],
        options: [null, ['未开始', '进行中'], null, null],
      }),
    );
    const { bridge } = officeExcel();
    renderAssistant(bridge, withModel);
    say('新建一个任务进度表');
    const card = await findCard('新工作表');
    const result = within(card).getByRole('region', { name: '结果内容' });
    await waitFor(() => expect(result).toHaveTextContent('待补充'));
    const rows = within(result).getAllByRole('row');
    expect(
      within(rows[rows.length - 1])
        .getAllByRole('cell')
        .map((cell) => cell.textContent),
    ).toEqual(['合计', '', '', '求和']);
    expect(within(result).queryByText(/▾/)).not.toBeInTheDocument();
  });

  it('lets go of a write that is prepared after the pane is gone', async () => {
    const user = userEvent.setup();
    let resolve!: (value: WritePlan) => void;
    const bridge = createDemoBridge('word', vi.fn());
    bridge.prepareWrite = () =>
      new Promise((done) => {
        resolve = done;
      });
    const { unmount } = renderAssistant(bridge);
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    unmount();
    const dispose = vi.fn().mockResolvedValue(undefined);
    const commit = vi.fn();
    await act(async () => resolve({ label: 'late', before: '', commit, dispose }));
    expect(dispose).toHaveBeenCalledTimes(1);
    expect(commit).not.toHaveBeenCalled();
  });
});
