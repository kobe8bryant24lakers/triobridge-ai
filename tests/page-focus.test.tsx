import { render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import type { HostBridge } from '../src/core/types';

const excel: HostBridge = {
  host: 'excel',
  mode: 'office',
  capabilities: { read: true, replace: false, insert: false, formula: true, slides: false },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
};

/** Opens a page from the pane's overflow menu, as the header offers it below 960px. */
async function open(user: ReturnType<typeof userEvent.setup>, name: string) {
  await user.click(screen.getByRole('button', { name: '更多选项' }));
  await user.click(screen.getByRole('menuitem', { name }));
}

describe('page headings', () => {
  it("focuses each page's heading after navigating", async () => {
    const user = userEvent.setup();
    render(<App officeBridge={excel} />);
    await open(user, '模型设置');
    expect(screen.getByRole('heading', { level: 1, name: '模型设置' })).toHaveFocus();
    await user.click(screen.getByRole('button', { name: '返回工作台' }));
    expect(screen.getByRole('heading', { level: 1, name: 'Excel 工作台' })).toHaveFocus();
    await open(user, '对话模式');
    expect(screen.getByRole('heading', { level: 1, name: '对话模式' })).toHaveFocus();
    await open(user, '使用指南');
    expect(screen.getByRole('heading', { level: 1, name: '使用指南' })).toHaveFocus();
  });

  it('does not move focus on first load', () => {
    render(<App officeBridge={excel} />);
    expect(document.activeElement).toBe(document.body);
  });

  it('drops the workspace headings', async () => {
    const user = userEvent.setup();
    render(<App officeBridge={excel} />);
    await open(user, '模型设置');
    expect(screen.queryByRole('heading', { name: '连接你的模型' })).not.toBeInTheDocument();
    expect(screen.queryByText('选择服务，填入 API Key，即可连接。')).not.toBeInTheDocument();
    await open(user, '对话模式');
    expect(
      screen.queryByText('了解插件用法、梳理 PPT 思路，或聊聊其他问题。'),
    ).not.toBeInTheDocument();
    await open(user, '使用指南');
    expect(screen.queryByRole('heading', { name: '把 AI 接入你的工作' })).not.toBeInTheDocument();
  });
});
