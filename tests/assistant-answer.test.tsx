import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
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
