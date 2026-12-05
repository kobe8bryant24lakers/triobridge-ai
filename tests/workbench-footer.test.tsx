import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';
import { chooseTask } from './helpers/shell';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
stubDialogMethods();
beforeEach(() => reply.mockReset());
afterEach(() => vi.unstubAllGlobals());

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
function officeWord(): HostBridge {
  return {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn().mockResolvedValue({
      text: '原文。',
      label: '测试选区',
      replace: vi.fn(),
      dispose: vi.fn().mockResolvedValue(undefined),
    }),
    prepareWrite: vi.fn().mockResolvedValue({
      label: '替换测试选区',
      before: '原文。',
      commit: vi.fn().mockResolvedValue(undefined),
    }),
  };
}
function setup(bridge: HostBridge) {
  render(
    <Workbench
      bridge={bridge}
      profiles={
        bridge.mode === 'demo'
          ? { profiles: [], activeId: '' }
          : { profiles: [profile], activeId: profile.id }
      }
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}
async function wordResult() {
  reply.mockResolvedValueOnce('新文。');
  setup(officeWord());
  await userEvent.click(screen.getByRole('button', { name: '读取选区' }));
  await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
  await screen.findByRole('region', { name: '结果内容' });
}
async function demoResult(host: 'excel', task?: string, instruction = '') {
  const user = userEvent.setup();
  setup(createDemoBridge(host, vi.fn()));
  if (task) await chooseTask(user, task);
  const read = screen.queryByRole('button', { name: '读取示例选区' });
  if (read) await user.click(read);
  if (instruction)
    fireEvent.change(screen.getByLabelText(/具体要求|补充要求/), {
      target: { value: instruction },
    });
  await user.click(screen.getByRole('button', { name: '生成预览' }));
  await screen.findByRole('region', { name: '结果内容' });
}
const toggle = () => screen.getByRole('button', { name: '更多写入方式' });
const menuItems = () => screen.getAllByRole('menuitem').map((item) => item.textContent);

describe('action footer', () => {
  it('offers the main write and the alternatives in one split button', async () => {
    await wordResult();
    expect(screen.getByRole('button', { name: '替换选区' })).toBeInTheDocument();
    await userEvent.click(toggle());
    expect(menuItems()).toEqual(['插入到光标处', '复制', '下载文本']);
  });

  it('uses the formula target in the write button', async () => {
    await demoResult('excel', undefined, '求和');
    expect(screen.getByRole('button', { name: '写入 销售汇总!B6' })).toBeInTheDocument();
  });

  it('answers offer Copy as the main action', async () => {
    await demoResult('excel', '解释公式');
    expect(screen.getByRole('button', { name: '复制' })).toBeInTheDocument();
    await userEvent.click(toggle());
    expect(menuItems()).toEqual(['下载文本']);
  });

  it('titles the dialog with the action', async () => {
    await wordResult();
    await userEvent.click(screen.getByRole('button', { name: '替换选区' }));
    const dialog = await screen.findByRole('dialog', { name: '替换选区？' });
    expect(within(dialog).getByRole('button', { name: '返回检查' })).toHaveFocus();
    expect(within(dialog).getByRole('button', { name: '确认写入' })).toBeInTheDocument();
  });

  it('returns focus to the split toggle after Back to review', async () => {
    await wordResult();
    await userEvent.click(toggle());
    await userEvent.click(screen.getByRole('menuitem', { name: '插入到光标处' }));
    const dialog = await screen.findByRole('dialog', { name: '插入到光标处？' });
    await userEvent.click(within(dialog).getByRole('button', { name: '返回检查' }));
    await waitFor(() => expect(toggle()).toHaveFocus());
  });

  it('discards the draft', async () => {
    await wordResult();
    await userEvent.click(screen.getByRole('button', { name: '放弃草稿' }));
    expect(screen.queryByRole('region', { name: '结果内容' })).not.toBeInTheDocument();
    await waitFor(() => expect(screen.getByRole('button', { name: '生成预览' })).toHaveFocus());
  });

  it('shows notices in the footer when a result exists', async () => {
    vi.stubGlobal('navigator', {
      ...navigator,
      clipboard: { writeText: vi.fn().mockResolvedValue(undefined) },
    });
    await wordResult();
    await userEvent.click(toggle());
    await userEvent.click(screen.getByRole('menuitem', { name: '复制' }));
    const footer = screen.getByRole('group', { name: '写入' });
    expect(await within(footer).findByRole('status')).toHaveTextContent('结果已复制。');
  });

  it('keeps the write note out of demo mode', async () => {
    await demoResult('excel', '解释公式');
    expect(screen.queryByText(/修改要求会连同当前草稿/)).not.toBeInTheDocument();
  });

  it('says what follow-ups send with a real model', async () => {
    await wordResult();
    expect(
      within(screen.getByRole('group', { name: '写入' })).getByText(/修改要求会连同当前草稿/),
    ).toBeInTheDocument();
  });
});
