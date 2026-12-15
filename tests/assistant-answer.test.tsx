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
import { EMPTY_RANGE, NO_SELECTION, NO_TEXT_SELECTION } from '../src/office/bridge';
import { createDemoBridge } from '../src/office/demo';
import type { PresentationSnapshot } from '../src/presentation/types';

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

function renderAssistant(bridge: HostBridge) {
  return render(
    <Assistant
      bridge={bridge}
      profiles={withModel}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}

function office(host: 'word' | 'excel', readSelection: HostBridge['readSelection']): HostBridge {
  return {
    host,
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection,
    prepareWrite: vi.fn(),
  };
}

/** PowerPoint's bridge, with its text read and its slide read replaced. */
function powerpoint(
  readSelection: HostBridge['readSelection'],
  slides?: PresentationSnapshot,
  canReadSlides = true,
) {
  const demo = createDemoBridge('powerpoint', vi.fn());
  const presentation = {
    ...demo.presentation!,
    capabilities: { ...demo.presentation!.capabilities, read: canReadSlides },
    read: vi.fn().mockResolvedValue(slides ?? snapshot([])),
  };
  const bridge: HostBridge = { ...demo, mode: 'office', readSelection, presentation };
  return { bridge, readSlides: presentation.read };
}

function snapshot(slides: PresentationSnapshot['slides']): PresentationSnapshot {
  return {
    scope: 'selected',
    slides,
    slideIds: slides.map((slide) => slide.id),
    selectedShapeIds: [],
    size: null,
    skipped: 0,
  };
}

function shape(id: string, text: string) {
  return { id, name: id, type: 'GeometricShape', left: 0, top: 0, width: 100, height: 40, text };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const findLog = () => screen.findByRole('log', { name: '对话记录' });
const sent = (call = 0): ChatMessage[] => reply.mock.calls[call][1];
const systemText = (call = 0) => String(sent(call)[0].content);
const documentContent = (call = 0) =>
  String(JSON.parse(String(sent(call)[1].content)).documentContent);

/** The general path: Chat's guidance for the app, then the question, and nothing else. */
async function expectGeneral(host: 'word' | 'excel' | 'powerpoint', question: string) {
  await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
  expect(sent()).toEqual([
    { role: 'system', content: generalInstruction(host) },
    { role: 'user', content: question },
  ]);
}

describe('answers in the box', () => {
  it('a Word question about a selection uses the ask prompt and shows what was read', async () => {
    reply.mockResolvedValueOnce('这段讲本季度的进展。');
    renderAssistant(
      office('word', vi.fn().mockResolvedValue({ text: '本季度收入增长。', label: 'Word' })),
    );
    say('这段在说什么？');
    const thread = await findLog();
    expect(await within(thread).findByRole('button', { name: '选区 · 8 字' })).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(systemText()).toContain(askTask().instruction);
    expect(documentContent()).toBe('本季度收入增长。');
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('本季度的进展');
  });

  it('a question with nothing read goes on the general path: no document text, the guidance sent', async () => {
    reply.mockResolvedValueOnce('在「设置」里连接模型后即可使用。');
    renderAssistant(office('word', vi.fn().mockRejectedValue(new Error(NO_SELECTION))));
    say('这个插件怎么用？');
    const thread = await findLog();
    await expectGeneral('word', '这个插件怎么用？');
    expect(within(thread).getByText('提问')).toBeInTheDocument();
    expect(within(thread).queryByRole('button', { name: /^选区/ })).not.toBeInTheDocument();
    expect(within(thread).queryByText(NO_SELECTION)).not.toBeInTheDocument();
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('连接模型');
  });

  it('Excel answers without a selection', async () => {
    reply.mockResolvedValueOnce('可以先选中数据再提问。');
    renderAssistant(office('excel', vi.fn().mockRejectedValue(new Error(EMPTY_RANGE))));
    say('这个插件怎么用？');
    const thread = await findLog();
    await expectGeneral('excel', '这个插件怎么用？');
    expect(within(thread).queryByText(EMPTY_RANGE)).not.toBeInTheDocument();
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('先选中数据');
  });

  it("an Excel question about the selected range keeps Excel's table prompt", async () => {
    reply.mockResolvedValueOnce('华东最高。');
    const table = JSON.stringify({
      address: 'A1:B2',
      values: [
        ['区域', '合计'],
        ['华东', 468],
      ],
    });
    renderAssistant(
      office('excel', vi.fn().mockResolvedValue({ text: table, label: '销售汇总!A1:B2' })),
    );
    say('哪个区域合计最高？');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(systemText()).toContain('只根据给定表格回答');
    expect(documentContent()).toBe(table);
  });

  it('a PowerPoint question reads the selected text', async () => {
    reply.mockResolvedValueOnce('讲清楚了。');
    const { bridge, readSlides } = powerpoint(
      vi.fn().mockResolvedValue({ text: '收入增长 12%', label: 'PowerPoint' }),
    );
    renderAssistant(bridge);
    say('这页讲清楚了吗？');
    const thread = await findLog();
    expect(await within(thread).findByRole('button', { name: '选区 · 8 字' })).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(systemText()).toContain(askTask().instruction);
    expect(documentContent()).toBe('收入增长 12%');
    expect(readSlides).not.toHaveBeenCalled();
  });

  it("with slides selected and no text, a PowerPoint question reads the slides' text", async () => {
    reply.mockResolvedValueOnce('结论清楚，数据还可以补充来源。');
    const { bridge, readSlides } = powerpoint(
      vi.fn().mockRejectedValue(new Error(NO_TEXT_SELECTION)),
      snapshot([
        {
          id: 's1',
          index: 0,
          title: '季度回顾',
          shapes: [shape('t', '季度回顾'), shape('b', '收入增长 12%')],
        },
      ]),
    );
    renderAssistant(bridge);
    say('这页讲清楚了吗？');
    const thread = await findLog();
    expect(
      await within(thread).findByRole('button', { name: '选中的 1 页 · 2 个对象' }),
    ).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(readSlides).toHaveBeenCalledWith('selected');
    expect(systemText()).toContain(askTask().instruction);
    expect(documentContent()).toBe('第 1 页：季度回顾\n收入增长 12%');
    expect(within(thread).queryByText(NO_TEXT_SELECTION)).not.toBeInTheDocument();
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('结论清楚');
  });

  it('answers a multi-sentence slide question with output instructions without proposing edits', async () => {
    const answer = '冬季读书会活动回顾，报名 135 人次，到场 126 人次';
    reply.mockResolvedValueOnce(answer);
    const { bridge, readSlides } = powerpoint(
      vi.fn().mockRejectedValue(new Error(NO_SELECTION)),
      snapshot([
        {
          id: 's1',
          index: 0,
          title: '冬季读书会活动回顾',
          shapes: [shape('a', '报名 135 人次'), shape('b', '到场 126 人次')],
        },
      ]),
    );
    const write = vi.spyOn(bridge, 'prepareWrite');
    renderAssistant(bridge);
    say('当前页的标题是什么？共有多少人次报名、多少人次到场？请只回答原文标题和两个人数。');
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent(answer);
    expect(readSlides).toHaveBeenCalledWith('selected');
    expect(reply).toHaveBeenCalledTimes(1);
    expect(systemText()).toContain(askTask().instruction);
    expect(documentContent()).toBe('第 1 页：冬季读书会活动回顾\n报名 135 人次\n到场 126 人次');
    expect(screen.queryByRole('button', { name: /应用所选/ })).not.toBeInTheDocument();
    expect(write).not.toHaveBeenCalled();
  });

  it.each([
    ['no slides come back', true],
    ['the slides cannot be read', false],
  ])(
    'a PowerPoint question with nothing readable is answered generally, without an error: %s',
    async (_case, canReadSlides) => {
      reply.mockResolvedValueOnce('可以先确定听众和目标。');
      const { bridge, readSlides } = powerpoint(
        vi.fn().mockRejectedValue(new Error(NO_TEXT_SELECTION)),
        snapshot([]),
        canReadSlides,
      );
      renderAssistant(bridge);
      say('这页讲清楚了吗？');
      const thread = await findLog();
      await expectGeneral('powerpoint', '这页讲清楚了吗？');
      expect(readSlides).toHaveBeenCalledTimes(canReadSlides ? 1 : 0);
      expect(within(thread).getByText('提问')).toBeInTheDocument();
      expect(within(thread).queryByRole('button', { name: /^选/ })).not.toBeInTheDocument();
      expect(within(thread).queryByText(NO_TEXT_SELECTION)).not.toBeInTheDocument();
      expect(within(thread).queryByRole('alert')).not.toBeInTheDocument();
      expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('听众');
    },
  );

  it('an answer over 100,000 characters is refused, with Retry', async () => {
    reply.mockResolvedValueOnce('长'.repeat(100_001));
    renderAssistant(office('word', vi.fn().mockRejectedValue(new Error(NO_SELECTION))));
    say('这个插件怎么用？');
    expect(
      await screen.findByText('回答超过 100,000 字符，请缩小问题范围后重试。'),
    ).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '重试' })).toBeInTheDocument();
    expect(screen.queryByText(/长{100}/)).not.toBeInTheDocument();
  });
});

describe('对话, the action that never reads', () => {
  async function pinChat(user: ReturnType<typeof userEvent.setup>) {
    await user.click(screen.getByRole('button', { name: '操作：自动' }));
    await user.click(screen.getByRole('menuitemradio', { name: '对话' }));
  }
  const question = '怎样把一个复杂的问题拆解成可执行的步骤？';

  it.each(['word', 'excel', 'powerpoint'] as const)('对话 never reads: %s', async (host) => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('先写下目标，再拆成小步。');
    const readSelection = vi.fn();
    const formulaTarget = vi.fn();
    const slides = powerpoint(readSelection);
    const bridge =
      host === 'powerpoint'
        ? slides.bridge
        : host === 'excel'
          ? {
              ...office('excel', readSelection),
              capabilities: {
                read: true,
                replace: true,
                insert: true,
                formula: true,
                slides: false,
              },
              formulaTarget,
            }
          : office('word', readSelection);
    renderAssistant(bridge);
    await pinChat(user);
    say(question);
    const thread = await findLog();
    await expectGeneral(host, question);
    expect(within(thread).getByText('对话')).toBeInTheDocument();
    expect(readSelection).not.toHaveBeenCalled();
    expect(formulaTarget).not.toHaveBeenCalled();
    expect(slides.readSlides).not.toHaveBeenCalled();
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('拆成小步');
  });

  it('neither does a redo as 对话', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('讲本季度收入。').mockResolvedValueOnce('可以先列出目标。');
    const read = vi.fn().mockResolvedValue({ text: '本季度收入增长。', label: 'Word' });
    renderAssistant(office('word', read));
    say('这段在说什么？');
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('本季度收入');
    const thread = screen.getByRole('log', { name: '对话记录' });
    await user.click(within(thread).getByRole('button', { name: '换成…' }));
    await user.click(screen.getByRole('menuitem', { name: '换成 对话' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(read).toHaveBeenCalledTimes(1);
    expect(sent(1)).toEqual([
      { role: 'system', content: generalInstruction('word') },
      { role: 'user', content: '这段在说什么？' },
    ]);
    expect(within(thread).getByText('对话')).toBeInTheDocument();
  });

  it.each([
    ['word', '例如：这个插件怎么用？'],
    ['excel', '例如：这个插件怎么用？'],
    ['powerpoint', '例如：帮我梳理一份 PPT 的思路'],
  ] as const)('the 对话… starter pins 对话 with its example: %s', async (host, example) => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge(host, vi.fn()));
    const starter = screen.getByRole('button', { name: '对话…' });
    expect(starter).toHaveAccessibleDescription('不读取文档，直接回答问题');
    // The last starter in each app.
    const list = within(starter.closest('ul')!).getAllByRole('button');
    expect(list[list.length - 1]).toBe(starter);
    await user.click(starter);
    expect(screen.getByRole('button', { name: '操作：对话' })).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', example);
    expect(box()).toHaveFocus();
  });

  it('对话 with pasted text answers from the paste', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('这段在讲迁移。');
    const read = vi.fn();
    renderAssistant(office('word', read));
    await pinChat(user);
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    const pasted = '本季度团队完成了迁移。';
    fireEvent.change(screen.getByRole('textbox', { name: '参考内容' }), {
      target: { value: pasted },
    });
    say('这段在讲什么？');
    const thread = await findLog();
    expect(
      await within(thread).findByRole('button', { name: `粘贴的文字 · ${pasted.length} 字` }),
    ).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(systemText()).toContain(askTask().instruction);
    expect(documentContent()).toBe(pasted);
    expect(read).not.toHaveBeenCalled();
    expect(within(thread).getByText('对话')).toBeInTheDocument();
  });
});

// What the Chat page did, as the box does it now.
describe('answers keep what Chat did', () => {
  function renderWith(bridge: HostBridge, profiles: ProfileState = withModel) {
    const handlers = { onChooseModel: vi.fn(), onSettings: vi.fn(), onBusyChange: vi.fn() };
    const view = render(<Assistant bridge={bridge} profiles={profiles} {...handlers} />);
    return { ...view, ...handlers };
  }

  it('the model menu waits while an answer runs, and keeps Model settings', async () => {
    const user = userEvent.setup();
    let answer!: (text: string) => void;
    reply.mockReturnValueOnce(new Promise((resolve) => (answer = resolve)));
    const { onSettings } = renderWith(
      office('word', vi.fn().mockRejectedValue(new Error(NO_SELECTION))),
    );
    const menu = screen.getByRole('button', { name: /^当前模型：测试模型/ });
    await user.type(box(), '这个插件怎么用？');
    await user.click(screen.getByRole('button', { name: '发送' }));
    await waitFor(() => expect(menu).toBeDisabled());
    // A click on Send leaves the caret in the box, as Chat did, for the next question.
    expect(box()).toHaveFocus();
    await act(async () => answer('先连接模型。'));
    expect(menu).toBeEnabled();
    expect(box()).toHaveFocus();
    await user.click(menu);
    await user.click(screen.getByRole('menuitem', { name: '模型设置…' }));
    expect(onSettings).toHaveBeenCalledTimes(1);
  });

  it('a failed answer retries once, without repeating the question', async () => {
    const user = userEvent.setup();
    reply
      .mockRejectedValueOnce(new Error('模型暂时不可用。'))
      .mockResolvedValueOnce('已恢复回答。');
    renderWith(office('word', vi.fn().mockRejectedValue(new Error(NO_SELECTION))));
    say('这个插件怎么配置模型？');
    expect(await screen.findByText('模型暂时不可用。')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '重试' }));
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('已恢复回答。');
    expect(sent(1)).toEqual(sent(0));
    expect(screen.getAllByText('这个插件怎么配置模型？')).toHaveLength(1);
  });

  it('closing the pane stops an answer that is still coming', async () => {
    reply.mockImplementationOnce(() => new Promise<string>(() => {}));
    const { unmount } = renderWith(
      office('word', vi.fn().mockRejectedValue(new Error(NO_SELECTION))),
    );
    say('解释一下如何组织材料。');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    const signal = reply.mock.calls[0][2];
    unmount();
    expect(signal?.aborted).toBe(true);
  });

  it('the shared service going offline blocks Send and keeps the typed words', async () => {
    const { parseSharedState } = await import('../src/core/shared-model-client');
    const shared = parseSharedState({
      version: 2,
      revision: 1,
      activeId: 'a',
      storage: 'macos-keychain',
      profiles: [
        {
          id: 'a',
          name: 'a',
          baseUrl: 'http://localhost:8001/v1',
          model: 'a',
          timeoutSeconds: 60,
          hasKey: true,
          revision: 1,
        },
      ],
    });
    const ready = {
      ...shared,
      mode: 'shared' as const,
      connection: 'ready' as const,
      legacyAvailable: false,
    };
    const bridge = office('word', vi.fn());
    const handlers = { onChooseModel: vi.fn(), onSettings: vi.fn(), onBusyChange: vi.fn() };
    const { rerender } = render(<Assistant bridge={bridge} profiles={ready} {...handlers} />);
    fireEvent.change(box(), { target: { value: '保留离线草稿。' } });
    rerender(
      <Assistant
        bridge={bridge}
        profiles={{ ...ready, connection: 'offline' as const }}
        {...handlers}
      />,
    );
    expect(screen.getByText('本机模型服务未就绪，请在模型设置中检查连接。')).toBeInTheDocument();
    expect(box()).toBeDisabled();
    expect(box()).toHaveValue('保留离线草稿。');
    fireEvent.keyDown(box(), { key: 'Enter' });
    expect(reply).not.toHaveBeenCalled();
    rerender(<Assistant bridge={bridge} profiles={ready} {...handlers} />);
    expect(box()).toHaveValue('保留离线草稿。');
    expect(screen.getByRole('button', { name: '发送' })).toBeEnabled();
  });

  it('a language switch keeps the typed words and the answer', async () => {
    reply.mockResolvedValueOnce('可以先列出你想表达的结论。');
    renderWith(office('word', vi.fn().mockRejectedValue(new Error(NO_SELECTION))));
    say('怎样整理想法？');
    expect(await screen.findByRole('region', { name: '回答' })).toHaveTextContent('结论');
    fireEvent.change(box(), { target: { value: '保留这段中文草稿。' } });
    act(() => setUiLanguage('en'));
    expect(screen.getByRole('textbox', { name: 'Your request' })).toHaveValue('保留这段中文草稿。');
    expect(screen.getByRole('region', { name: 'Answer' })).toHaveTextContent('结论');
    expect(screen.getByRole('button', { name: 'Send' })).toBeEnabled();
  });
});
