import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import { complete, ModelError } from '../src/core/model-client';
import { emptyProfile, type ProfileState } from '../src/core/profile-store';
import type { ChatMessage } from '../src/core/types';
import type { MemoryDocument } from '../src/document/memory';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { textsOf } from './helpers/document';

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

function renderWord({ auto = false, profiles = withModel, onWrite = vi.fn() } = {}) {
  if (auto) localStorage.setItem('triobridge.edit-mode.v1', 'auto');
  const bridge = createDemoBridge('word', onWrite);
  const doc = bridge.document as MemoryDocument;
  render(
    <Assistant
      bridge={bridge}
      profiles={profiles}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { doc, user: userEvent.setup() };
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
const fix = { op: 'edit', p: 5, find: '的的', with: '的' };
const summary = { op: 'insert', after: 1, text: '# 摘要\n\n进展**顺利**。\n\n- 指南已上线' };

describe('Word’s conversation', () => {
  it('begins with what can be asked, and nothing has to be chosen first', async () => {
    const { user } = renderWord();
    expect(screen.getByText('要对这份文档做什么？')).toBeInTheDocument();
    expect(box()).toHaveAttribute('placeholder', '例如：把第二段改短，并统一标题格式');
    answer({ say: '改好了。', changes: [fix] });
    await user.click(screen.getByRole('button', { name: '校对全文' }));
    expect(await screen.findByText('改好了。')).toBeInTheDocument();
    expect(said(0)).toContain('校对全文：改正错别字');
    expect(said(0)).toContain('WORDS TWICE: ¶5');
    expect(asked(0)[0].content).toContain('inside Word');
    expect(screen.getByText(/整篇文档 · \d+ 字/)).toBeInTheDocument();
  });

  it('lists changes as they will be marked, applies those that are ticked, and takes them back', async () => {
    answer({ think: '有重复的字，也缺摘要。', say: '改好了。', changes: [fix, summary] });
    const { doc, user } = renderWord();
    const before = textsOf(doc);
    say('改正错别字，再加一段摘要');
    const proposal = await screen.findByRole('group', { name: '准备这样改' });
    const lines = within(proposal).getAllByRole('checkbox');
    expect(lines.map((line) => line.closest('label')!.textContent)).toEqual([
      '待解决：去掉“的”',
      '新增“摘要”，2 段',
    ]);
    const [words, added] = within(proposal).getAllByRole('listitem');
    // What goes is struck through between the words around it.
    expect(within(words).getByText('的', { selector: 'del' })).toBeVisible();
    expect(words).toHaveTextContent('入门指南的的英文版还没有完成。');
    expect(within(added).getByText('摘要').closest('[data-level="1"]')).toBeVisible();
    expect(within(added).getByText('顺利', { selector: 'strong' })).toBeVisible();
    expect(added).toHaveTextContent('• 指南已上线');
    expect(textsOf(doc)).toEqual(before);
    await user.click(lines[0]);
    await user.click(button('应用 1 项改动')!);
    await idle();
    expect(textsOf(doc).slice(0, 5)).toEqual([
      ...['季度工作回顾', '摘要', '进展顺利。', '指南已上线', '进展'],
    ]);
    expect(doc.info().tracked).toBeGreaterThan(0);
    await user.click(button('在文档中显示')!);
    await waitFor(() => expect(doc.selected).toMatchObject({ from: { at: 2 }, to: { at: 4 } }));
    await user.click(button('撤销')!);
    expect(await screen.findByText('已撤销，文档和之前一样。')).toBeInTheDocument();
    expect(textsOf(doc)).toEqual(before);
    expect(doc.info().tracked).toBe(0);
  });

  it('makes them at once in Auto-edit, and takes tracked ones over with a click', async () => {
    answer({ say: '改好了。', changes: [fix] });
    const { doc, user } = renderWord({ auto: true });
    say('改正错别字');
    expect(await screen.findByText('改好了。')).toBeInTheDocument();
    await idle();
    expect(textsOf(doc)[4]).toBe('入门指南的英文版还没有完成。');
    expect(doc.info().tracked).toBe(1);
    expect(box()).toHaveAttribute('placeholder', '继续说要改什么，或提问');
    await user.click(button('接受修订')!);
    expect(await screen.findByText('已接受这些修订。')).toBeInTheDocument();
    expect(doc.info().tracked).toBe(0);
    expect(textsOf(doc)[4]).toBe('入门指南的英文版还没有完成。');
    expect(button('接受修订')).toBeNull();
    // It can still be taken back.
    await user.click(button('撤销')!);
    await screen.findByText('已撤销，文档和之前一样。');
    expect(textsOf(doc)[4]).toBe('入门指南的的英文版还没有完成。');
  });

  it('lists the first of many changes, and the others on request', async () => {
    const changes = [...'甲乙丙丁戊己庚辛壬癸子丑'].map((name) => ({
      ...{ op: 'insert', at: 'end', text: `${name}项说明。` },
    }));
    answer({ say: '加好了。', changes });
    const { user } = renderWord({ auto: true });
    say('在最后加 12 条说明');
    await screen.findByText('加好了。');
    await idle();
    expect(within(latest()).getAllByRole('listitem')).toHaveLength(8);
    await user.click(button('显示其余 4 项改动')!);
    expect(within(latest()).getAllByRole('listitem')).toHaveLength(12);
  });

  it('answers with paragraphs that can be pressed', async () => {
    answer({ say: '还有两件事（¶5–¶6），负责人见 **¶9**。', changes: [] });
    const { doc, user } = renderWord();
    say('还有什么没完成？');
    await user.click(await screen.findByRole('button', { name: '¶5–¶6' }));
    await waitFor(() => expect(doc.selected).toMatchObject({ from: { at: 5 }, to: { at: 6 } }));
    expect(screen.getByRole('button', { name: '¶9' })).toHaveAttribute(
      'title',
      '在文档中显示这一段',
    );
  });

  it('says why it asks in Auto-edit, too', async () => {
    const gone = { say: '删掉了。', changes: [{ op: 'delete', p: 3 }] };
    answer(gone);
    answer(gone);
    const { doc } = renderWord({ auto: true });
    say('写得好一点');
    expect(await screen.findByRole('group', { name: '要这样改吗？' })).toBeInTheDocument();
    expect(within(latest()).getByText(/这样会删掉内容，而你没有这样要求/)).toBeInTheDocument();
    expect(button('应用，以后不再问')).toBeNull();
    expect(doc.log).toEqual([]);
  });

  it('knows a yes, and what came before it', async () => {
    answer({ say: '这样改可以吗？', changes: [fix] });
    const { doc } = renderWord();
    say('改正错别字');
    await screen.findByRole('group', { name: '准备这样改' });
    say('好');
    await waitFor(() => expect(textsOf(doc)[4]).toBe('入门指南的英文版还没有完成。'));
    await idle();
    answer({
      say: '改短了。',
      changes: [{ op: 'edit', p: 5, find: '还没有完成', with: '未完成' }],
    });
    say('再短一点');
    await screen.findByText('改短了。');
    expect(said(1)).toContain('LAST CHANGED\n¶5 “入门指南的英文版还没有完成。”');
    expect(reply).toHaveBeenCalledTimes(2);
  });
});

describe('what goes along with a request in Word', () => {
  it('can be nothing but the selected text', async () => {
    const { doc, user } = renderWord();
    doc.selected = { from: { at: 5, offset: 0 }, to: { at: 6, offset: 5 } };
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitemcheckbox', { name: /只看选中的文字/ }));
    answer({ say: '两件事都没完成。', changes: [] });
    say('这里说了什么？');
    expect(await screen.findByText('两件事都没完成。')).toBeInTheDocument();
    expect(said(0)).toContain('¶6 • 两个客户还');
    expect(said(0)).not.toMatch(/季度|运营组|24 小时/);
    expect(screen.getByText(/只看选中的 \d+ 字/)).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: '看整篇文档' }));
    expect(screen.queryByRole('button', { name: '看整篇文档' })).toBeNull();
  });

  it('can be written without tracking, which is kept for the next time', async () => {
    const { doc, user } = renderWord({ auto: true });
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    const track = screen.getByRole('menuitemcheckbox', { name: /用修订标出改动/ });
    expect(track).toHaveAttribute('aria-checked', 'true');
    await user.click(track);
    expect(localStorage.getItem('triobridge.track-changes.v1')).toBe('off');
    answer({ say: '改好了。', changes: [fix] });
    say('改正错别字');
    await screen.findByText('改好了。');
    await idle();
    expect([doc.info().tracked, textsOf(doc)[4]]).toEqual([0, '入门指南的英文版还没有完成。']);
    expect(button('接受修订')).toBeNull();
  });

  it('can be pasted text and files, and a report is still there', async () => {
    const onWrite = vi.fn();
    const { user } = renderWord({ onWrite });
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    const items = screen.getAllByRole('menuitem').map((item) => item.textContent);
    expect(items).toEqual(['参考文件…', '粘贴文字', '写报告…']);
    await user.click(screen.getByRole('menuitem', { name: '粘贴文字' }));
    fireEvent.change(screen.getByRole('textbox', { name: '参考内容' }), {
      target: { value: '预算 500 万' },
    });
    answer({ say: '加上了预算。', changes: [] });
    say('加上预算');
    await screen.findByText('加上了预算。');
    expect(said(0)).toContain('ATTACHED FILES');
    expect(said(0)).toContain('预算 500 万');
    await user.click(screen.getByRole('button', { name: '添加内容' }));
    await user.click(screen.getByRole('menuitem', { name: '写报告…' }));
    expect(screen.getByRole('button', { name: '不用「写报告」' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '先列提纲' })).toBeInTheDocument();
  });
});

describe('when a request in Word fails', () => {
  it('says so, and goes on from there', async () => {
    reply.mockRejectedValueOnce(new ModelError('连接失败', 'network'));
    const { user } = renderWord();
    say('改正错别字');
    const again = await screen.findByRole('button', { name: '重试' });
    answer({ say: '改好了。', changes: [fix] });
    await user.click(again);
    expect(await screen.findByText('改好了。')).toBeInTheDocument();
    expect(await screen.findByRole('group', { name: '准备这样改' })).toBeInTheDocument();
  });

  it('has a fixed answer in the demo without a model', async () => {
    const { doc } = renderWord({ auto: true, profiles: { profiles: [], activeId: '' } });
    say('检查错别字和标题');
    expect(await screen.findByText(/我改了一个重复的词和一个错字/)).toBeInTheDocument();
    await idle();
    expect(doc.info().paragraphs[6]).toMatchObject({ text: '下一步', level: 1 });
    say('还有什么没完成？');
    expect(await screen.findByRole('button', { name: '¶5' })).toBeInTheDocument();
  });
});
