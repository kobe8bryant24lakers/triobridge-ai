import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { createDemoBridge } from '../src/office/demo';
import { chooseTask } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
beforeEach(() => reply.mockReset());

const profile = {
  ...emptyProfile(),
  name: '测试模型',
  model: 'test',
  baseUrl: 'https://x.test/v1',
};

function officeWord(): HostBridge {
  return {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn().mockResolvedValue({
      text: '一二三四五六七八九十一二三四五六七八九十',
      label: '测试选区',
      replace: vi.fn(),
      dispose: vi.fn().mockResolvedValue(undefined),
    }),
    prepareWrite: vi.fn(),
  };
}

function renderWorkbench(bridge: HostBridge, withModel = true) {
  render(
    <Workbench
      bridge={bridge}
      profiles={
        withModel ? { profiles: [profile], activeId: profile.id } : { profiles: [], activeId: '' }
      }
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}
const source = () => screen.getByLabelText('参考内容');
const instruction = () => screen.getByLabelText(/具体要求|补充要求/);

describe('compose column', () => {
  it('shows the read selection as a summary and collapses the text', async () => {
    const user = userEvent.setup();
    renderWorkbench(officeWord());
    await user.click(screen.getByRole('button', { name: '读取选区' }));
    expect(screen.getByText('测试选区 · 20 字符')).toBeInTheDocument();
    const toggle = screen.getByRole('button', { name: '显示原文' });
    expect(toggle).toHaveAttribute('aria-expanded', 'false');
    expect(source()).not.toBeVisible();
    await user.click(toggle);
    expect(source()).toBeVisible();
    expect(screen.getByRole('button', { name: '收起原文' })).toHaveAttribute(
      'aria-expanded',
      'true',
    );
  });

  it('keeps the paste box open when nothing was read', () => {
    renderWorkbench(officeWord());
    expect(source()).toBeVisible();
    expect(screen.getByText(/在 Word 中选中文字，然后点「读取选区」/)).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '显示原文' })).not.toBeInTheDocument();
  });

  it('offers 重新读取 after a read', async () => {
    const user = userEvent.setup();
    renderWorkbench(officeWord());
    await user.click(screen.getByRole('button', { name: '读取选区' }));
    expect(screen.getByRole('button', { name: '重新读取' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '读取选区' })).not.toBeInTheDocument();
  });

  it('fills and appends chips', async () => {
    const user = userEvent.setup();
    renderWorkbench(officeWord());
    await user.click(screen.getByRole('button', { name: '更简短' }));
    await user.click(screen.getByRole('button', { name: '更正式' }));
    expect(instruction()).toHaveValue('更简短；更正式');
    expect(instruction()).toHaveFocus();
  });

  it('swaps chips for the language select when translating', async () => {
    const user = userEvent.setup();
    renderWorkbench(officeWord());
    await chooseTask(user, '翻译文本');
    expect(screen.queryByRole('button', { name: '更简短' })).not.toBeInTheDocument();
    expect(screen.getByRole('combobox', { name: '目标语言' })).toBeInTheDocument();
  });

  it('generates with Ctrl+Enter', async () => {
    reply.mockResolvedValue('改写结果');
    renderWorkbench(officeWord());
    fireEvent.change(source(), { target: { value: '需要改写的原文' } });
    fireEvent.keyDown(instruction(), { key: 'Enter', ctrlKey: true });
    await waitFor(() => expect(reply).toHaveBeenCalledOnce());
  });

  it('does not generate on Ctrl+Enter during composition', () => {
    renderWorkbench(officeWord());
    fireEvent.change(source(), { target: { value: '需要改写的原文' } });
    fireEvent.compositionStart(instruction());
    fireEvent.keyDown(instruction(), { key: 'Enter', ctrlKey: true, isComposing: true });
    expect(reply).not.toHaveBeenCalled();
  });

  it('turns Generate into Stop and then Generate again', async () => {
    const user = userEvent.setup();
    let finish!: (text: string) => void;
    reply.mockImplementationOnce(() => new Promise((resolve) => (finish = resolve)));
    renderWorkbench(officeWord());
    fireEvent.change(source(), { target: { value: '需要改写的原文' } });
    await user.click(screen.getByRole('button', { name: '生成预览' }));
    expect(await screen.findByRole('button', { name: '停止' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '生成预览' })).not.toBeInTheDocument();
    finish('改写结果');
    expect(await screen.findByRole('button', { name: '重新生成' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: '生成预览' })).not.toBeInTheDocument();
  });

  it('shows the formula target in the source row', async () => {
    const user = userEvent.setup();
    renderWorkbench(createDemoBridge('excel', vi.fn()), false);
    expect(
      screen.getByText('先在 Excel 中选中要放公式的单元格，生成时会读取它周围的表格。'),
    ).toBeInTheDocument();
    await user.type(instruction(), '求和');
    await user.click(screen.getByRole('button', { name: '生成预览' }));
    expect(await screen.findAllByText('销售汇总!B6 · 表格 A1:D5')).not.toHaveLength(0);
  });
});
