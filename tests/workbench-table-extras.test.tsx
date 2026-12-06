import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { chooseTask } from './helpers/shell';

// A model's table keeps its rows when a total or dropdown it proposed doesn't fit (piece 4c).
vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

describe('tables from a model', () => {
  it('drops a dropdown or total that does not fit the rows, and keeps the rest', async () => {
    reply.mockResolvedValueOnce(
      JSON.stringify({
        name: '任务进度',
        headers: ['任务', '状态', '收入', '工时'],
        formats: ['text', 'text', 'number', 'number'],
        rows: [
          ['A', '未开始', 100, 8],
          ['B', '待补充', '待补充', 6],
        ],
        totals: [null, null, 'sum', 'sum'],
        options: [null, ['未开始', '进行中'], null, null],
      }),
    );
    const bridge: HostBridge = {
      host: 'excel',
      mode: 'office',
      capabilities: {
        read: true,
        replace: false,
        insert: false,
        formula: true,
        slides: false,
        table: true,
      },
      readSelection: vi.fn(),
      prepareWrite: vi.fn(),
    };
    const profile = {
      ...emptyProfile(),
      name: '测试模型',
      model: 'm',
      baseUrl: 'https://x.test/v1',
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
    await chooseTask(userEvent, '创建数据表');
    fireEvent.change(screen.getByLabelText(/具体要求/), { target: { value: '任务进度表' } });
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    const result = () => screen.getByRole('region', { name: '结果内容' });
    await waitFor(() => expect(result()).toHaveTextContent('待补充'));
    const rows = within(result()).getAllByRole('row');
    expect(
      within(rows[rows.length - 1])
        .getAllByRole('cell')
        .map((cell) => cell.textContent),
    ).toEqual(['合计', '', '', '求和']);
    expect(within(result()).queryByText(/▾/)).not.toBeInTheDocument();
  });
});
