import { StrictMode } from 'react';
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { HostBridge, SelectionSnapshot } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { NO_SELECTION } from '../src/office/bridge';
import { DEMO_SOURCES, createDemoBridge } from '../src/office/demo';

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

function officeWord(readSelection: HostBridge['readSelection']): HostBridge {
  return {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection,
    prepareWrite: vi.fn(),
  };
}

const box = () => screen.getByRole('textbox', { name: '输入要求' });
async function say(text: string) {
  fireEvent.change(box(), { target: { value: text } });
  fireEvent.keyDown(box(), { key: 'Enter' });
}
const log = () => screen.getByRole('log', { name: '对话记录' });
// The message joins the thread once what it works on has been read.
const findLog = () => screen.findByRole('log', { name: '对话记录' });
const userMessage = (call = 0) => JSON.parse(String(reply.mock.calls[call][1][1].content));

describe('sending reads the selection, routes the request and shows the result', () => {
  it('a starter reads the selection, shows what was read, and answers in a card', async () => {
    const user = userEvent.setup();
    const bridge = createDemoBridge('word', vi.fn());
    renderAssistant(bridge);
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const thread = log();
    expect(within(thread).getByText('改写润色')).toBeInTheDocument();
    const chip = within(thread).getByRole('button', {
      name: `选区 · ${DEMO_SOURCES.word.length.toLocaleString()} 字`,
    });
    await user.click(chip);
    expect(chip).toHaveAttribute('aria-expanded', 'true');
    expect(within(thread).getByRole('region', { name: '读取的内容' })).toHaveTextContent(
      DEMO_SOURCES.word.slice(0, 20),
    );
    expect(await screen.findByRole('region', { name: '草稿' })).toBeInTheDocument();
    expect(screen.getByText('固定演示样例 · 未调用 AI')).toBeInTheDocument();
    // The starters give way to the conversation.
    expect(screen.queryByRole('button', { name: '提炼摘要' })).not.toBeInTheDocument();
  });

  it('a starter that sends moves focus to the box, however soon the answer comes', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValueOnce('改写后的文字。');
    renderAssistant(createDemoBridge('word', vi.fn()), withModel);
    // The starter goes away as the conversation starts; focus must not go with it.
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    expect(await screen.findByRole('region', { name: '草稿' })).toHaveTextContent('改写后的文字');
    expect(box()).toHaveFocus();
  });

  it('sent messages and earlier results follow a language switch', async () => {
    const user = userEvent.setup();
    act(() => setUiLanguage('en'));
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: 'Rewrite' }));
    await screen.findByRole('region', { name: 'Draft' });
    // A new request with Auto files the draft away as a one-line summary.
    await user.click(screen.getByRole('button', { name: /^Action: / }));
    await user.click(screen.getByRole('menuitemradio', { name: 'Auto' }));
    const request = screen.getByRole('textbox', { name: 'Your request' });
    fireEvent.change(request, { target: { value: 'Summarize this' } });
    fireEvent.keyDown(request, { key: 'Enter' });
    expect(await screen.findByRole('group', { name: 'Draft · Not used' })).toBeInTheDocument();
    act(() => setUiLanguage('zh-CN'));
    const thread = log();
    expect(within(thread).getByRole('group', { name: '草稿 · 未使用' })).toBeInTheDocument();
    const first = within(thread).getAllByRole('article')[0];
    expect(within(first).getByText('改写润色')).toBeInTheDocument();
    expect(within(first).getByRole('button', { name: /^选区 · .+ 字$/ })).toBeInTheDocument();
  });

  it('routes a typed Excel question to Ask, and keeps focus in the box', async () => {
    renderAssistant(createDemoBridge('excel', vi.fn()));
    box().focus();
    await say('哪个区域合计最高？');
    const thread = await findLog();
    expect(within(thread).getByText('提问')).toBeInTheDocument();
    expect(within(thread).getByText('哪个区域合计最高？')).toBeInTheDocument();
    expect(box()).toHaveValue('');
    const card = await screen.findByRole('region', { name: '回答' });
    expect(card).toHaveTextContent('华东');
    expect(box()).toHaveFocus();
  });

  it('answers render formatted in every app', async () => {
    reply.mockResolvedValueOnce('## 结论\n\n华东最高。');
    renderAssistant(createDemoBridge('excel', vi.fn()), withModel);
    await say('哪个区域合计最高？');
    const card = await screen.findByRole('region', { name: '回答' });
    expect(await within(card).findByRole('heading', { name: '结论' })).toBeInTheDocument();
  });

  it('a formula reads its target cell, not the selection', async () => {
    const user = userEvent.setup();
    const bridge = createDemoBridge('excel', vi.fn());
    const readSelection = vi.spyOn(bridge, 'readSelection');
    const formulaTarget = vi.spyOn(bridge as Required<HostBridge>, 'formulaTarget');
    renderAssistant(bridge);
    await user.click(screen.getByRole('button', { name: '写公式…' }));
    await say('计算季度合计');
    expect(await within(await findLog()).findByText('写公式')).toBeInTheDocument();
    expect(
      await within(log()).findByRole('button', { name: '目标 销售汇总!B6 · 表格 A1:D5' }),
    ).toBeInTheDocument();
    expect(formulaTarget).toHaveBeenCalledTimes(1);
    expect(readSelection).not.toHaveBeenCalled();
    expect(await screen.findByRole('region', { name: '公式' })).toHaveTextContent('=SUM(B2:B4)');
  });

  it('a formula stops when its target is not one cell, and the model is not called', async () => {
    const bridge: HostBridge = {
      host: 'excel',
      mode: 'office',
      capabilities: { read: true, replace: false, insert: false, formula: true, slides: false },
      formulaTarget: vi.fn().mockRejectedValue(new Error('请先选中一个要放公式的单元格。')),
      readSelection: vi.fn(),
      prepareWrite: vi.fn(),
    };
    renderAssistant(bridge, withModel);
    await say('用公式计算合计');
    const thread = await findLog();
    expect(await within(thread).findByText('请先选中一个要放公式的单元格。')).toBeInTheDocument();
    expect(within(thread).getByText('写公式')).toBeInTheDocument();
    expect(screen.queryByRole('region', { name: '公式' })).not.toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
    expect(bridge.readSelection).not.toHaveBeenCalled();
  });

  it('a task that needs a selection stops at an empty one, and the model is not called', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('项目进度邮件');
    const bridge = officeWord(vi.fn().mockRejectedValue(new Error(NO_SELECTION)));
    renderAssistant(bridge, withModel);
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    expect(await within(log()).findByText(NO_SELECTION)).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
    expect(screen.queryByRole('region', { name: '草稿' })).not.toBeInTheDocument();
    // A draft runs without a selection, and nothing was read to show.
    await say('写一封邮件');
    expect(await within(log()).findByText('起草内容')).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(userMessage().documentContent).toBe('');
    expect(within(log()).queryByRole('button', { name: /^选区/ })).not.toBeInTheDocument();
  });

  it('retries a request stopped by an empty selection, reading the selection again', async () => {
    const user = userEvent.setup();
    const read = vi
      .fn()
      .mockRejectedValueOnce(new Error(NO_SELECTION))
      .mockResolvedValueOnce({ text: '原文。', label: 'Word' });
    reply.mockResolvedValueOnce('改写后的文字。');
    renderAssistant(officeWord(read), withModel);
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    expect(await within(log()).findByText(NO_SELECTION)).toBeInTheDocument();
    // The starters are gone; Retry sends the same request once something is selected.
    await user.click(within(log()).getByRole('button', { name: '重试' }));
    expect(await screen.findByRole('region', { name: '草稿' })).toHaveTextContent('改写后的文字');
    expect(read).toHaveBeenCalledTimes(2);
    expect(within(log()).getAllByText('改写润色')).toHaveLength(2);
    // Only a request that is still stopped offers it.
    expect(within(log()).queryByRole('button', { name: '重试' })).not.toBeInTheDocument();
  });

  it('treats a blank selection as no selection, and releases it', async () => {
    const user = userEvent.setup();
    const dispose = vi.fn().mockResolvedValue(undefined);
    const bridge = officeWord(vi.fn().mockResolvedValue({ text: '  \n', label: 'Word', dispose }));
    renderAssistant(bridge, withModel);
    await user.click(screen.getByRole('button', { name: '提炼摘要' }));
    expect(await within(log()).findByText(NO_SELECTION)).toBeInTheDocument();
    expect(dispose).toHaveBeenCalledTimes(1);
    expect(reply).not.toHaveBeenCalled();
  });

  it('shows another read error under the message and still answers a question', async () => {
    reply.mockResolvedValue('回答');
    const bridge = officeWord(vi.fn().mockRejectedValue(new Error('Office 暂时无法读取。')));
    renderAssistant(bridge, withModel);
    await say('这段在说什么？');
    expect(await within(await findLog()).findByText('Office 暂时无法读取。')).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(within(log()).getByText('提问')).toBeInTheDocument();
  });

  it('pasted text is the source, and the selection is not read', async () => {
    const user = userEvent.setup();
    reply.mockResolvedValue('本季度，团队完成了迁移。');
    const readSelection = vi.fn();
    renderAssistant(officeWord(readSelection), withModel);
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    const pasted = '本季度团队完成了迁移。';
    fireEvent.change(screen.getByRole('textbox', { name: '参考内容' }), {
      target: { value: pasted },
    });
    await say('更正式');
    expect(
      await within(log()).findByRole('button', { name: `粘贴的文字 · ${pasted.length} 字` }),
    ).toBeInTheDocument();
    expect(within(log()).getByText('改写润色')).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(userMessage().documentContent).toBe(pasted);
    expect(readSelection).not.toHaveBeenCalled();
  });

  it('counts pasted text only near the limit, and blocks it past the limit', async () => {
    const user = userEvent.setup();
    renderAssistant(officeWord(vi.fn()), withModel);
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    const paste = screen.getByRole('textbox', { name: '参考内容' });
    fireEvent.change(paste, { target: { value: '字'.repeat(24_000) } });
    expect(screen.queryByText(/\/ 30,000/)).not.toBeInTheDocument();
    fireEvent.change(paste, { target: { value: '字'.repeat(26_000) } });
    expect(screen.getByText('26,000 / 30,000')).toBeInTheDocument();
    fireEvent.change(paste, { target: { value: '字'.repeat(30_001) } });
    expect(screen.getByText(/参考内容超出 1 字符/)).toBeInTheDocument();
    fireEvent.change(box(), { target: { value: '更正式' } });
    expect(screen.getByRole('button', { name: '发送' })).toBeDisabled();
  });

  it('stops a request, and Retry asks again without reading', async () => {
    const user = userEvent.setup();
    reply.mockImplementation(
      (_model, _messages, signal) =>
        new Promise((_, reject) =>
          signal?.addEventListener('abort', () => reject(new Error('已取消生成。'))),
        ),
    );
    const readSelection = vi.fn().mockResolvedValue({ text: '原文', label: 'Word' });
    renderAssistant(officeWord(readSelection), withModel);
    await say('更正式一些');
    await user.click(await screen.findByRole('button', { name: '停止' }));
    expect(await screen.findByText('已停止。')).toBeInTheDocument();
    reply.mockResolvedValue('更正式的原文');
    await user.click(screen.getByRole('button', { name: '重试' }));
    // A rewrite reads as tracked changes, so its text is split across the changes.
    await waitFor(() =>
      expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent('更正式的原文'),
    );
    expect(reply).toHaveBeenCalledTimes(2);
    expect(readSelection).toHaveBeenCalledTimes(1);
  });

  it('says what it is doing, and with which model, while the answer comes', async () => {
    reply.mockImplementationOnce(() => new Promise(() => {}));
    const readSelection = vi.fn().mockResolvedValue({ text: '原文', label: 'Word' });
    renderAssistant(officeWord(readSelection), withModel);
    await say('更正式一些');
    // The card has no kind yet: it is the result to come.
    const card = await screen.findByRole('region', { name: '结果' });
    expect(within(card).getByRole('status')).toHaveTextContent('正在改写测试模型');
    expect(within(card).queryByRole('region', { name: '结果内容' })).not.toBeInTheDocument();
  });

  it('ignores a second send while generating', async () => {
    let finish!: (snapshot: SelectionSnapshot) => void;
    const readSelection = vi.fn(
      () =>
        new Promise<SelectionSnapshot>((done) => {
          finish = done;
        }),
    );
    reply.mockResolvedValue('结果');
    renderAssistant(officeWord(readSelection), withModel);
    fireEvent.change(box(), { target: { value: '更正式一些' } });
    fireEvent.keyDown(box(), { key: 'Enter' });
    fireEvent.keyDown(box(), { key: 'Enter' });
    // A starter, if still shown, is disabled while the first request reads.
    const starter = screen.queryByRole('button', { name: '提炼摘要' });
    if (starter) fireEvent.click(starter);
    expect(readSelection).toHaveBeenCalledTimes(1);
    await act(async () => finish({ text: '原文', label: 'Word' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(screen.getAllByText('更正式一些')).toHaveLength(1);
  });

  it('translates to the language the request names', async () => {
    reply.mockResolvedValue('今四半期、チームは移行を完了しました。');
    renderAssistant(
      officeWord(vi.fn().mockResolvedValue({ text: '本季度', label: 'Word' })),
      withModel,
    );
    await say('翻译成日文');
    expect(await within(await findLog()).findByText('翻译 → 日语')).toBeInTheDocument();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(userMessage().targetLanguage).toBe('日语');
  });

  it('releases a selection that arrives after the pane is gone, under StrictMode', async () => {
    let finish!: (snapshot: SelectionSnapshot) => void;
    const bridge = officeWord(
      () =>
        new Promise<SelectionSnapshot>((done) => {
          finish = done;
        }),
    );
    const { unmount } = render(
      <StrictMode>
        <Assistant
          bridge={bridge}
          profiles={withModel}
          onChooseModel={vi.fn()}
          onSettings={vi.fn()}
          onBusyChange={vi.fn()}
        />
      </StrictMode>,
    );
    await userEvent.click(screen.getByRole('button', { name: '改写润色' }));
    unmount();
    const dispose = vi.fn().mockResolvedValue(undefined);
    await act(async () => finish({ text: 'late', label: 'late', dispose }));
    expect(dispose).toHaveBeenCalledTimes(1);
    expect(reply).not.toHaveBeenCalled();
  });
});
