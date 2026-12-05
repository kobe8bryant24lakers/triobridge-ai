import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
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

const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
const word = (): HostBridge => ({
  host: 'word',
  mode: 'office',
  capabilities: {
    read: true,
    replace: true,
    insert: true,
    formula: false,
    slides: false,
    document: true,
  },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
});
function setup(bridge: HostBridge = word()) {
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
const panel = () => within(screen.getByRole('region', { name: '结果预览' }));
function source(text: string) {
  fireEvent.change(screen.getByLabelText('参考内容'), { target: { value: text } });
}
function instruct(text: string) {
  fireEvent.change(screen.getByLabelText(/具体要求|补充要求/), { target: { value: text } });
}
const generate = () =>
  userEvent.click(screen.getByRole('button', { name: /^(生成预览|重新生成)$/ }));

describe('result panel', () => {
  it('titles the result by kind', async () => {
    reply.mockResolvedValueOnce('改写后的文字');
    setup();
    source('原文');
    await generate();
    expect(await panel().findByRole('heading', { name: '草稿' })).toBeInTheDocument();
  });

  it('titles an Excel answer', async () => {
    const user = userEvent.setup();
    setup(createDemoBridge('excel', vi.fn()));
    await chooseTask(user, '表格问答');
    await user.click(screen.getByRole('button', { name: '读取示例选区' }));
    instruct('哪个区域最高？');
    await generate();
    expect(await panel().findByRole('heading', { name: '回答' })).toBeInTheDocument();
  });

  it('shows one line while generating', async () => {
    reply.mockImplementationOnce(() => new Promise(() => {}));
    setup();
    source('原文');
    await generate();
    expect(panel().getByRole('status')).toHaveTextContent(/正在生成….*测试模型/);
    expect(screen.queryByRole('region', { name: '结果内容' })).not.toBeInTheDocument();
  });

  it('shows a failure in the result area with Try again', async () => {
    reply
      .mockResolvedValueOnce('旧结果')
      .mockRejectedValueOnce(new Error('模型服务错误'))
      .mockResolvedValueOnce('新结果');
    setup();
    source('原文');
    await generate();
    await waitFor(() =>
      expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent('旧结果'),
    );
    await generate();
    expect(await panel().findByRole('alert')).toHaveTextContent('模型服务错误');
    expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent('旧结果');
    await userEvent.click(panel().getByRole('button', { name: '重试' }));
    await waitFor(() =>
      expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent('新结果'),
    );
    expect(panel().queryByRole('alert')).not.toBeInTheDocument();
  });

  it('shows the figure check', async () => {
    const user = userEvent.setup();
    reply
      .mockResolvedValueOnce('参加人数分别为 18、24 和 30。')
      .mockResolvedValueOnce('增长 41.7%。');
    setup();
    source('共有 18、24 和 30 人参加。');
    await generate();
    expect(await panel().findByText('原文中的 3 个数字都已保留')).toBeInTheDocument();
    await chooseTask(user, '起草内容');
    instruct('写一份通知');
    await generate();
    expect(await panel().findByText('原文中没有：41.7%')).toBeInTheDocument();
  });

  it('names the total when it lists only the first figures', async () => {
    reply.mockResolvedValueOnce('数据：1、2、3、4、5、6、7、8、9、10。');
    setup();
    source('没有数字的原文。');
    instruct('写一份通知');
    await generate();
    // In Chinese, "A、B 等 N 个" gives the total, not how many are left out.
    expect(
      await panel().findByText('原文中没有：1、2、3、4、5、6、7、8 等 10 个'),
    ).toBeInTheDocument();
  });

  it('counts report figures from the files as source', async () => {
    reply.mockResolvedValueOnce(
      JSON.stringify({
        title: '三季度报告',
        sections: [{ heading: '收入', paragraphs: ['九月收入 1840 万，同比增长 12%。'] }],
      }),
    );
    setup();
    await chooseTask(userEvent, '结构化报告');
    await userEvent.upload(screen.getByLabelText('选择素材文件'), [
      new File(['九月收入 1840 万。'], 'notes.md', { type: 'text/markdown' }),
    ]);
    await screen.findByRole('button', { name: '参考文件 · 1 份已选' });
    instruct('写三季度经营报告');
    await generate();
    const line = await panel().findByText(/^原文中没有：/);
    expect(line).toHaveTextContent('原文中没有：12%');
    expect(line).not.toHaveTextContent('1840');
  });

  it('keeps the refine names in a compact form', async () => {
    reply.mockResolvedValueOnce('改写后的文字');
    setup();
    source('原文');
    await generate();
    expect(await screen.findByRole('textbox', { name: '继续调整' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '发送修改要求' })).toBeInTheDocument();
    const history = screen.getByText('历史（1）');
    expect(history.tagName).toBe('SUMMARY');
    expect(
      within(history.closest('details')!).getByRole('button', {
        name: '清空编辑对话',
        hidden: true,
      }),
    ).toBeInTheDocument();
  });
});
