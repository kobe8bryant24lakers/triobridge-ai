import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Assistant } from '../src/components/assistant/Assistant';
import type { HostBridge } from '../src/core/types';
import { createDemoBridge } from '../src/office/demo';

afterEach(() => vi.unstubAllGlobals());

function renderAssistant(bridge: HostBridge) {
  return render(
    <Assistant
      bridge={bridge}
      profiles={{ profiles: [], activeId: '' }}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}
function say(text: string) {
  const box = screen.getByRole('textbox', { name: '输入要求' });
  fireEvent.change(box, { target: { value: text } });
  fireEvent.keyDown(box, { key: 'Enter' });
}
const findCard = (name: string) => screen.findByRole('region', { name });
const footer = (card: HTMLElement) => within(card).getByRole('group', { name: '写入' });
const follows = (first: Element, second: Element) =>
  Boolean(first.compareDocumentPosition(second) & Node.DOCUMENT_POSITION_FOLLOWING);

describe('a result card', () => {
  it('has Copy beside the main write, and not in its menu', async () => {
    const user = userEvent.setup();
    const writeText = vi.fn().mockResolvedValue(undefined);
    vi.stubGlobal('navigator', { ...navigator, clipboard: { writeText } });
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    await user.click(within(footer(card)).getByRole('button', { name: '更多写入方式' }));
    expect(screen.getAllByRole('menuitem').map((item) => item.textContent)).toEqual([
      '插入到光标处',
      '下载文本',
    ]);
    await user.keyboard('{Escape}');
    await user.click(within(footer(card)).getByRole('button', { name: '复制' }));
    expect(writeText).toHaveBeenCalledOnce();
    expect(await within(card).findByText('结果已复制。')).toBeInTheDocument();
  });

  it('writes in the brand colour, and leaves an answer’s Copy quiet', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const draft = await findCard('草稿');
    expect(within(draft).getByRole('button', { name: '替换选区' })).toHaveClass(
      'ui-button--primary',
    );
    await user.click(screen.getByRole('button', { name: /^操作：/ }));
    await user.click(screen.getByRole('menuitemradio', { name: '提问' }));
    say('重点是什么？');
    const answer = await findCard('回答');
    const buttons = within(footer(answer)).getAllByRole('button');
    expect(buttons.map((button) => button.textContent || button.title)).toEqual([
      '复制',
      '更多写入方式',
      '放弃',
    ]);
    expect(buttons[0]).toHaveClass('ui-button--secondary');
    expect(within(footer(answer)).getAllByRole('button', { name: '复制' })).toHaveLength(1);
  });

  it('shows a formula in its cell, as Excel’s formula bar does', async () => {
    renderAssistant(createDemoBridge('excel', vi.fn()));
    say('用公式求和 B2:B4');
    const card = await findCard('公式');
    const bar = within(card).getByRole('region', { name: '结果内容' });
    expect(within(bar).getByText('B6')).toHaveAttribute('title', '销售汇总!B6');
    expect(within(bar).getByText('=SUM(B2:B4)')).toBeInTheDocument();
  });

  it('shows no cell for a formula made without a target, as in the native window', async () => {
    const bridge = createDemoBridge('excel', vi.fn());
    delete (bridge as { formulaTarget?: unknown }).formulaTarget;
    renderAssistant(bridge);
    say('用公式求和 B2:B4');
    const card = await findCard('公式');
    const bar = within(card).getByRole('region', { name: '结果内容' });
    expect(within(bar).getByText('=SUM(B2:B4)')).toBeInTheDocument();
    expect(bar.querySelector('.formula-bar-cell')).toBeNull();
  });

  it('says where a result came from after its checks', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    const content = within(card).getByRole('region', { name: '结果内容' });
    const check = within(card).getByText('原文中的 2 个数字都已保留');
    const from = within(card).getByText('固定演示样例 · 未调用 AI');
    expect(follows(content, check)).toBe(true);
    expect(follows(check, from)).toBe(true);
    expect(follows(from, footer(card))).toBe(true);
  });

  it('opens editing from an icon, and names what ends it', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    const edit = within(card).getByRole('button', { name: '编辑' });
    expect(edit).toHaveClass('ui-icon-button');
    await user.click(edit);
    for (const name of ['完成编辑', '取消本轮编辑'])
      expect(within(card).getByRole('button', { name })).toHaveTextContent(name);
    // The keyboard stays where it was: Edit becomes Done, and Done becomes Edit.
    expect(within(card).getByRole('button', { name: '完成编辑' })).toHaveFocus();
    await user.keyboard('{Enter}');
    expect(within(card).getByRole('button', { name: '编辑' })).toHaveFocus();
  });

  it('shows 已写入 in place of its size once written, and 放弃 puts it away', async () => {
    const user = userEvent.setup();
    renderAssistant(createDemoBridge('word', vi.fn()));
    await user.click(screen.getByRole('button', { name: '改写润色' }));
    const card = await findCard('草稿');
    expect(within(card).getByText(/^\d+ 处修改$/)).toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '替换选区' }));
    expect(await within(card).findByText('已写入')).toBeInTheDocument();
    expect(within(card).queryByText(/^\d+ 处修改$/)).not.toBeInTheDocument();
    await user.click(within(card).getByRole('button', { name: '放弃' }));
    expect(screen.getByRole('group', { name: '草稿 · 已写入' })).toBeInTheDocument();
  });
});
