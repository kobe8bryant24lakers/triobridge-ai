import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge, HostKind, SelectionSnapshot, WritePlan } from '../src/core/types';
import { setUiLanguage, t } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
stubDialogMethods();

beforeEach(() => {
  reply.mockReset();
});
afterEach(() => act(() => setUiLanguage('zh-CN')));

const model = { ...emptyProfile(), id: 'm', name: '测试模型', model: 'm', apiKey: 'k' };
const withModel: ProfileState = { profiles: [model], activeId: 'm' };
type User = ReturnType<typeof userEvent.setup>;
type Commit = WritePlan['commit'];

/** An Office app whose every write is the given one. */
function office(host: HostKind, commit: Commit = async () => {}, plan: Partial<WritePlan> = {}) {
  const snapshot: SelectionSnapshot = {
    text: '项目第一阶段已经完成。',
    label: '选区',
    replace: vi.fn(),
    dispose: vi.fn(async () => {}),
  };
  const word = host === 'word';
  const excel = host === 'excel';
  const demo = createDemoBridge(host, vi.fn());
  const bridge: HostBridge = {
    host,
    mode: 'office',
    presentation: demo.presentation,
    ...(excel && {
      formulaTarget: async () => ({
        address: 'Sheet1!E2',
        worksheetId: 'w1',
        context: '{"target":"E2"}',
        label: 'Sheet1!E2',
      }),
    }),
    capabilities: {
      read: true,
      replace: word,
      insert: word,
      document: word,
      formula: excel,
      table: excel,
      slides: host === 'powerpoint',
    },
    readSelection: vi.fn(async () => snapshot),
    prepareWrite: vi.fn(async () => ({ label: '写入', before: '', commit, ...plan })),
  };
  return bridge;
}
function renderAssistant(bridge: HostBridge, profiles: ProfileState = withModel): User {
  render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return userEvent.setup();
}
const box = () => screen.getByRole('textbox', { name: /^(输入要求|Your request)$/ });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const card = (name: string) => screen.findByRole('region', { name });
const press = (user: User, root: HTMLElement, name: string | RegExp) =>
  user.click(within(root).getByRole('button', { name }));
/** What the footer says was written, and how to undo it. */
const written = (root: HTMLElement) => {
  const line = root.querySelector('.written')!;
  return [
    line.querySelector('.written__text')?.textContent,
    line.querySelector('.written__undo')?.textContent,
  ];
};
async function pin(user: User, label: string) {
  await user.click(screen.getByRole('button', { name: /^操作：/ }));
  await user.click(screen.getByRole('menuitemradio', { name: label }));
}

const REPORT = JSON.stringify({
  title: '三季度经营报告',
  sections: [{ heading: '收入', paragraphs: ['九月收入 1840 万。'] }],
});
const TABLE = JSON.stringify({
  name: '项目跟踪',
  headers: ['任务', '工时'],
  formats: ['text', 'number'],
  rows: [['A', 8]],
});
const OUTLINE = JSON.stringify({
  slides: ['现状', '问题', '下一步'].map((title) => ({ title, bullets: ['要点'] })),
});
const layout = (i: number, count: number) =>
  i === 0 ? 'cover' : i === count - 1 ? 'closing' : 'bullets';
const plan = (count: number) =>
  JSON.stringify({
    title: '季度复盘',
    slides: Array.from({ length: count }, (_, i) => ({
      title: `第 ${i + 1} 页结论`,
      layout: layout(i, count),
      points: ['要点'],
      sources: [],
    })),
  });
const deck = (count: number) =>
  JSON.stringify({
    title: '季度复盘',
    slides: Array.from({ length: count }, (_, i) => ({
      title: `第 ${i + 1} 页`,
      layout: layout(i, count),
      ...(layout(i, count) === 'bullets' ? { bullets: ['内容'] } : { subtitle: '副标题' }),
      notes: '备注',
      sources: [],
    })),
  });

const UNDO: [string, string] = ['可用 Office 撤销', 'Undo in Office'];
type Write = [string, () => Promise<HTMLElement>, [string, string], [string, string]];
const WRITES: Write[] = [
  [
    'a replaced selection',
    async () => {
      reply.mockResolvedValueOnce('第一阶段已完成。');
      const user = renderAssistant(office('word'));
      say('更正式一些');
      const draft = await card('草稿');
      await press(user, draft, '替换选区');
      return draft;
    },
    ['已替换选区', 'Selection replaced'],
    UNDO,
  ],
  [
    'text put in at the cursor',
    async () => {
      reply.mockResolvedValueOnce('第一阶段已完成。');
      const user = renderAssistant(office('word'));
      say('更正式一些');
      const draft = await card('草稿');
      await press(user, draft, '更多写入方式');
      await user.click(screen.getByRole('menuitem', { name: '插入到光标处' }));
      return draft;
    },
    ['已插入到光标处', 'Inserted at the cursor'],
    UNDO,
  ],
  [
    'a report',
    async () => {
      reply.mockResolvedValueOnce(REPORT);
      const user = renderAssistant(office('word'));
      await pin(user, '写报告');
      say('写三季度经营报告');
      const report = await card('报告');
      await press(user, report, '插入报告');
      return report;
    },
    ['已插入报告', 'Report inserted'],
    UNDO,
  ],
  [
    'a new sheet, by the name Excel gave it',
    async () => {
      reply.mockResolvedValueOnce(TABLE);
      const user = renderAssistant(
        office('excel', async () => ({
          done: () => t('已新建工作表「项目跟踪 (2)」。', 'Created the sheet “项目跟踪 (2)”.'),
        })),
      );
      await pin(user, '新建表格');
      say('项目跟踪表');
      const sheet = await card('新工作表');
      await press(user, sheet, '创建新工作表');
      return sheet;
    },
    ['已新建工作表「项目跟踪 (2)」', 'Created the sheet “项目跟踪 (2)”'],
    ['删除该工作表即可撤销', 'Delete the sheet to undo'],
  ],
  [
    'a new sheet from a window that does not say its name',
    async () => {
      reply.mockResolvedValueOnce(TABLE);
      const user = renderAssistant(office('excel'));
      await pin(user, '新建表格');
      say('项目跟踪表');
      const sheet = await card('新工作表');
      await press(user, sheet, '创建新工作表');
      return sheet;
    },
    ['已新建工作表', 'Sheet created'],
    ['删除该工作表即可撤销', 'Delete the sheet to undo'],
  ],
  [
    'a formula filled down',
    async () => {
      reply.mockResolvedValueOnce('=SUM(A2:D2)');
      const user = renderAssistant(
        office(
          'excel',
          async () => ({
            done: () => t('已在 E2:E5 写入公式。', 'Wrote the formula to E2:E5.'),
          }),
          {
            choices: [
              { id: 'cell', label: '只写入 E2' },
              { id: 'column', label: '填充 E2:E5（4 行）' },
            ],
          },
        ),
      );
      say('用公式计算合计');
      const formula = await card('公式');
      await press(user, formula, '更多写入方式');
      await user.click(screen.getByRole('menuitem', { name: '填充到下方…' }));
      await user.click(await screen.findByRole('button', { name: '确认写入' }));
      return formula;
    },
    ['已在 E2:E5 写入公式', 'Wrote the formula to E2:E5'],
    UNDO,
  ],
  [
    'a formula in the cell it was made for',
    async () => {
      reply.mockResolvedValueOnce('=SUM(A2:D2)');
      const user = renderAssistant(office('excel'));
      say('用公式计算合计');
      const formula = await card('公式');
      await press(user, formula, '写入 Sheet1!E2');
      return formula;
    },
    ['已写入 Sheet1!E2', 'Written to Sheet1!E2'],
    UNDO,
  ],
  [
    'slides from an outline',
    async () => {
      reply.mockResolvedValueOnce(OUTLINE);
      const user = renderAssistant(office('powerpoint'));
      await pin(user, '演示大纲');
      say('季度回顾');
      const outline = await card('大纲');
      await press(user, outline, '创建幻灯片');
      return outline;
    },
    ['已在末尾添加 3 页', '3 slides added at the end'],
    UNDO,
  ],
  [
    'a deck at the end',
    async () => {
      reply.mockResolvedValueOnce(plan(3)).mockResolvedValueOnce(deck(3));
      const user = renderAssistant(office('powerpoint'));
      say('做一份 3 页的季度汇报');
      await user.click(await screen.findByRole('button', { name: '按规划生成 3 页' }));
      const built = await card('演示稿');
      await user.click(await within(built).findByRole('button', { name: '插入当前演示稿末尾' }));
      return built;
    },
    ['已在末尾插入 3 页', 'Inserted 3 slides at the end'],
    UNDO,
  ],
  [
    'a deck after the selected slide',
    async () => {
      reply.mockResolvedValueOnce(plan(3)).mockResolvedValueOnce(deck(3));
      const user = renderAssistant(office('powerpoint'));
      say('做一份 3 页的季度汇报');
      await user.click(await screen.findByRole('button', { name: '按规划生成 3 页' }));
      const built = await card('演示稿');
      await user.click(await within(built).findByRole('button', { name: '更多使用方式' }));
      await user.click(screen.getByRole('menuitem', { name: '插入到选中页后' }));
      return built;
    },
    ['已在原第 1 页后插入 3 页', 'Inserted 3 slides after slide 1'],
    UNDO,
  ],
  [
    'changes to slides',
    async () => {
      reply.mockResolvedValueOnce(
        JSON.stringify({
          summary: '标题更短',
          changes: [{ slideId: 'demo-1', shapeId: 'title', text: '回顾' }],
        }),
      );
      const user = renderAssistant(office('powerpoint'));
      say('把标题改短一点');
      const changes = await card('幻灯片修改');
      await user.click(await within(changes).findByRole('button', { name: '应用所选 1 项改动' }));
      return changes;
    },
    ['已应用 1 项改动', '1 change applied'],
    UNDO,
  ],
  [
    'a chart',
    async () => {
      reply.mockResolvedValueOnce(
        JSON.stringify({ type: 'line', title: '销售趋势', reason: '看趋势用折线' }),
      );
      const user = renderAssistant(office('powerpoint'));
      return insertChart(user);
    },
    ['已在末尾插入图表', 'Chart inserted at the end'],
    UNDO,
  ],
  [
    'anything in the browser demo',
    async () => {
      const user = renderAssistant(createDemoBridge('word', vi.fn()), {
        profiles: [],
        activeId: '',
      });
      await user.click(screen.getByRole('button', { name: '改写润色' }));
      const draft = await card('草稿');
      await press(user, draft, '替换选区');
      return draft;
    },
    ['已替换选区', 'Selection replaced'],
    ['演示文档，真实文件未动', 'Demo only; no file changed'],
  ],
];
async function insertChart(user: User) {
  await user.click(screen.getByRole('button', { name: '添加内容' }));
  await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
  const area = screen.getByRole('textbox', { name: '参考内容' });
  await waitFor(() => expect(area).toHaveFocus());
  fireEvent.change(area, { target: { value: 'Month,Sales\nJan,120\nFeb,150' } });
  say('画一张图表');
  const chart = await card('图表');
  await within(chart).findByRole('heading', { name: '销售趋势' });
  await user.click(await within(chart).findByRole('button', { name: '插入可编辑图表' }));
  return chart;
}

describe('after a write', () => {
  it.each(WRITES)('says what became of %s, and how to undo it', async (_, write, text, undo) => {
    const root = await write();
    await waitFor(() => expect(root.querySelector('.written')).not.toBeNull());
    expect(written(root)).toEqual([text[0], undo[0]]);
    // The header still says how much there is, not that it was written.
    expect(within(root).queryByText('已写入')).not.toBeInTheDocument();
    // Nothing here is out of use, and nothing sounds like taking it back.
    const footer = root.querySelector<HTMLElement>('.action-footer')!;
    for (const button of within(footer).queryAllByRole('button')) expect(button).toBeEnabled();
    expect(within(footer).queryByRole('button', { name: '放弃' })).not.toBeInTheDocument();
    act(() => setUiLanguage('en'));
    expect(written(root)).toEqual([text[1], undo[1]]);
  });

  it('keeps the size in the header, Copy beside it, and what still works behind ⋯', async () => {
    reply.mockResolvedValueOnce('第一阶段已完成。');
    const user = renderAssistant(office('word'));
    say('更正式一些');
    const draft = await card('草稿');
    const size = within(draft).getByText(/^\d+ 处修改$/).textContent!;
    await press(user, draft, '替换选区');
    await waitFor(() => expect(draft.querySelector('.written')).not.toBeNull());
    expect(within(draft).getByText(size)).toBeInTheDocument();
    const footer = within(draft).getByRole('group', { name: '写入' });
    expect(
      within(footer)
        .getAllByRole('button')
        .map((b) => b.title),
    ).toEqual(['复制', '更多操作']);
    await press(user, footer, '更多操作');
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual(['下载文本']);
  });

  it('keeps what a deck can still do behind ⋯', async () => {
    const [, write] = WRITES.find(([name]) => name === 'a deck at the end')!;
    const built = await write();
    await waitFor(() => expect(built.querySelector('.written')).not.toBeNull());
    const footer = built.querySelector<HTMLElement>('.action-footer')!;
    await userEvent.click(within(footer).getByRole('button', { name: '更多操作' }));
    // Inserting again would double the deck; what this app can still do with it stays.
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual([
      '在工作副本中继续编辑',
    ]);
  });

  it('puts a warning about the write above it', async () => {
    reply.mockResolvedValueOnce('=SUM(A2:D2)');
    const user = renderAssistant(
      office('excel', async () => ({
        warning: '已在 E2 写入公式，但有 1 个结果出错：E2 #DIV/0!。',
      })),
    );
    say('用公式计算合计');
    const formula = await card('公式');
    await press(user, formula, '写入 Sheet1!E2');
    const warning = await within(formula).findByText(/有 1 个结果出错/);
    const line = formula.querySelector('.written')!;
    expect(warning.compareDocumentPosition(line) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
  });

  it('brings the write back when the result is edited, and when it is refined', async () => {
    reply.mockResolvedValueOnce('第一阶段已完成。').mockResolvedValueOnce('一期完成。');
    const user = renderAssistant(office('word'));
    say('更正式一些');
    const draft = await card('草稿');
    await press(user, draft, '替换选区');
    await waitFor(() => expect(draft.querySelector('.written')).not.toBeNull());
    await press(user, draft, '编辑');
    fireEvent.change(within(draft).getByLabelText('编辑结果'), { target: { value: '改过的。' } });
    await press(user, draft, '完成编辑');
    expect(draft.querySelector('.written')).toBeNull();
    // The selection was let go: what still works without it leads.
    await press(user, draft, '插入到光标处');
    await waitFor(() => expect(written(draft)[0]).toBe('已插入到光标处'));
    await pin(user, '修改结果');
    say('再短一点');
    await waitFor(() => expect(draft).toHaveTextContent('一期完成。'));
    expect(draft.querySelector('.written')).toBeNull();
    expect(within(draft).getByRole('button', { name: '插入到光标处' })).toBeEnabled();
  });

  it('lets a chart changed since then be inserted again', async () => {
    reply.mockResolvedValueOnce(
      JSON.stringify({ type: 'line', title: '销售趋势', reason: '看趋势用折线' }),
    );
    const user = renderAssistant(office('powerpoint'));
    const chart = await insertChart(user);
    await waitFor(() => expect(chart.querySelector('.written')).not.toBeNull());
    await user.click(within(chart).getByText('图表设置'));
    await user.selectOptions(within(chart).getByLabelText('图表类型'), 'column');
    expect(chart.querySelector('.written')).toBeNull();
    expect(within(chart).getByRole('button', { name: '插入可编辑图表' })).toBeEnabled();
  });

  it('keeps the keyboard in the card, and calls the finished run written', async () => {
    reply.mockResolvedValueOnce('第一阶段已完成。').mockResolvedValueOnce('一期完成。');
    const user = renderAssistant(office('word'));
    say('更正式一些');
    const draft = await card('草稿');
    within(draft).getByRole('button', { name: '替换选区' }).focus();
    await user.keyboard('{Enter}');
    await waitFor(() => expect(draft.querySelector('.written')).not.toBeNull());
    await waitFor(() => expect(within(draft).getByRole('group', { name: '写入' })).toHaveFocus());
    await user.tab();
    expect(within(draft).getByRole('button', { name: '复制' })).toHaveFocus();
    say('再短一点');
    expect(await screen.findByRole('group', { name: '草稿 · 已写入' })).toBeInTheDocument();
  });

  it.each([
    ['word', 0, '选中下一段，继续输入要求', 'Select the next passage, then type'],
    ['excel', 6, '选中下一处数据，继续输入要求', 'Select the next cells, then type'],
    ['powerpoint', 7, '继续输入要求，或选中要改的页', 'Type, or select slides to change'],
  ] as const)('asks for the next thing in %s', async (_, write, zh, en) => {
    const root = await WRITES[write][1]();
    await waitFor(() => expect(root.querySelector('.written')).not.toBeNull());
    expect(box()).toHaveAttribute('placeholder', zh);
    act(() => setUiLanguage('en'));
    expect(box()).toHaveAttribute('placeholder', en);
  });
});
