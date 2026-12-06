import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { createDemoBridge } from '../src/office/demo';
import { stubDialogMethods } from './helpers/dialog';

vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const giveUp = vi.hoisted(() => ({ value: false }));
vi.mock('../src/core/markup', async (original) => {
  const real = await original<typeof import('../src/core/markup')>();
  return {
    ...real,
    markupOf: (...args: Parameters<typeof real.markupOf>) =>
      giveUp.value ? undefined : real.markupOf(...args),
  };
});
const reply = vi.mocked(complete);
stubDialogMethods();
beforeEach(() => {
  reply.mockReset();
  giveUp.value = false;
});
afterEach(() => vi.unstubAllGlobals());

const SOURCE = 'The cat sat on the mat.';
const RESULT = 'The dog sat on a mat.';
const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };

function setup(source = SOURCE) {
  const bridge: HostBridge = {
    host: 'word',
    mode: 'office',
    capabilities: { read: true, replace: true, insert: true, formula: false, slides: false },
    readSelection: vi.fn().mockResolvedValue({
      text: source,
      label: '测试选区',
      replace: vi.fn(),
      dispose: vi.fn().mockResolvedValue(undefined),
    }),
    prepareWrite: vi.fn().mockResolvedValue({
      label: '替换测试选区',
      before: source,
      commit: vi.fn().mockResolvedValue(undefined),
    }),
  };
  render(
    <Workbench
      bridge={bridge}
      profiles={{ profiles: [profile], activeId: profile.id }}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return bridge;
}
async function generateRewrite(answer = RESULT) {
  reply.mockResolvedValueOnce(answer);
  await userEvent.click(screen.getByRole('button', { name: '读取选区' }));
  await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
  await screen.findByRole('region', { name: '结果内容' });
}
const changes = () =>
  within(screen.getByRole('region', { name: '结果内容' })).getAllByRole('button', {
    name: /删除：|插入：|已拒绝/,
  });
async function reject(index: number) {
  const change = changes()[index];
  change.focus();
  await userEvent.keyboard('{Enter}');
  await userEvent.click(screen.getByRole('menuitemradio', { name: '拒绝' }));
}
const panel = () => within(screen.getByRole('region', { name: '结果预览' }));

describe('markup view', () => {
  it('shows tracked changes by default', async () => {
    setup();
    await generateRewrite();
    expect(screen.getByRole('radio', { name: '修订' })).toHaveAttribute('aria-checked', 'true');
    expect(changes()).toHaveLength(2);
    expect(changes()[0]).toHaveTextContent(/删除：cat.*插入：dog/);
    expect(panel().getByText('2 处修改')).toBeInTheDocument();
  });

  it('rejects one change from the keyboard', async () => {
    setup();
    await generateRewrite();
    const first = changes()[0];
    first.focus();
    await userEvent.keyboard('{Enter}');
    expect(screen.getByRole('menu', { name: '修改 1/2' })).toBeInTheDocument();
    expect(screen.getByRole('menuitemradio', { name: '接受' })).toHaveFocus();
    await userEvent.keyboard('{ArrowDown}{Enter}');
    expect(panel().getByText('接受 1 / 2 处修改')).toBeInTheDocument();
    expect(changes()[0]).toHaveFocus();
    expect(changes()[0]).toHaveTextContent('cat');
  });

  it('writes the merged text', async () => {
    const bridge = setup();
    await generateRewrite();
    await reject(0);
    await userEvent.click(screen.getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(bridge.prepareWrite).toHaveBeenCalled());
    expect(vi.mocked(bridge.prepareWrite).mock.calls[0][2]).toBe('The cat sat on a mat.');
    expect(screen.getByRole('region', { name: '即将写入的结果' })).toHaveTextContent(
      'The cat sat on a mat.',
    );
  });

  it('copies the merged text', async () => {
    const writeText = vi.fn().mockResolvedValue(undefined);
    vi.stubGlobal('navigator', { ...navigator, clipboard: { writeText } });
    setup();
    await generateRewrite();
    await reject(1);
    await userEvent.click(screen.getByRole('button', { name: '更多写入方式' }));
    await userEvent.click(screen.getByRole('menuitem', { name: '复制' }));
    expect(writeText).toHaveBeenCalledWith('The dog sat on the mat.');
  });

  it('rejecting every change disables writing', async () => {
    setup();
    await generateRewrite();
    await reject(0);
    await reject(1);
    expect(screen.getByRole('button', { name: '替换选区' })).toBeDisabled();
  });

  it('builds follow-ups on the reviewed text', async () => {
    setup();
    await generateRewrite();
    await reject(0);
    reply.mockResolvedValueOnce('The cat sat on a rug.');
    fireEvent.change(screen.getByLabelText('继续调整'), { target: { value: '换个词' } });
    await userEvent.click(screen.getByRole('button', { name: '发送修改要求' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    // The rejected change stays rejected: the model revises the merged draft.
    const request = JSON.stringify(reply.mock.calls[1][1]);
    expect(request).toContain('The cat sat on a mat.');
    expect(request).not.toContain(RESULT);
    await userEvent.click(screen.getByText('历史（2）'));
    expect(screen.getAllByText('The cat sat on a mat.', { exact: false }).length).toBeGreaterThan(
      0,
    );
  });

  it('checks figures in the text as reviewed', async () => {
    setup('Revenue was 18 million, said the team in Beijing.');
    await generateRewrite('Revenue was high, said the team in Shanghai.');
    expect(panel().getByText('草稿缺少：18')).toBeInTheDocument();
    await reject(0);
    expect(panel().getByText('原文中的 1 个数字都已保留')).toBeInTheDocument();
    expect(panel().queryByText('草稿缺少：18')).not.toBeInTheDocument();
  });

  it('turns markup off for formatted results', async () => {
    setup();
    await generateRewrite('# 标题\n\n正文');
    expect(screen.getByRole('radio', { name: '修订' })).toBeDisabled();
    expect(panel().getByText('含格式的结果只显示最终稿')).toBeInTheDocument();
  });

  it('turns markup off when the diff gives up', async () => {
    giveUp.value = true;
    setup();
    await generateRewrite();
    expect(screen.getByRole('radio', { name: '修订' })).toBeDisabled();
    expect(panel().getByText('改动太多，无法逐处标注')).toBeInTheDocument();
  });

  it('shows the final text when switched', async () => {
    setup();
    await generateRewrite();
    await reject(0);
    await userEvent.click(screen.getByRole('radio', { name: '最终稿' }));
    expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent(
      'The cat sat on a mat.',
    );
    expect(screen.queryAllByRole('button', { name: /删除：|插入：/ })).toHaveLength(0);
  });

  it("PowerPoint's rewrite task shows markup too", async () => {
    const user = userEvent.setup();
    render(
      <Workbench
        bridge={createDemoBridge('powerpoint', vi.fn())}
        profiles={{ profiles: [], activeId: '' }}
        onChooseModel={vi.fn()}
        onSettings={vi.fn()}
        onBusyChange={vi.fn()}
      />,
    );
    await user.click(screen.getByRole('button', { name: /^任务：/ }));
    await user.click(screen.getByRole('menuitemradio', { name: '文案与大纲' }));
    await user.click(screen.getByRole('radio', { name: '改写文案' }));
    await user.click(screen.getByRole('button', { name: '读取示例选区' }));
    await user.click(screen.getByRole('button', { name: '生成预览' }));
    await screen.findByRole('region', { name: '结果内容' });
    expect(screen.getByRole('radiogroup', { name: '视图' })).toBeInTheDocument();
  });
});
