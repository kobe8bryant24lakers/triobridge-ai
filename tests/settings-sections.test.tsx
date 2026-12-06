import { render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import App from '../src/App';
import { ModelSettings } from '../src/components/ModelSettings';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';

function profiles() {
  const first = { ...emptyProfile(), name: '工作模型', model: 'gpt-x' };
  const second = { ...emptyProfile(), name: '本地模型', model: 'qwen3' };
  return { profiles: [first, second], activeId: second.id };
}

describe('settings sections', () => {
  it('groups settings into sections under headings', () => {
    render(<ModelSettings state={profiles()} onSave={vi.fn()} />);
    const headings = screen.getAllByRole('heading', { level: 2 }).map((h) => h.textContent);
    expect(headings).toEqual(['模型', '连接', '配置管理']);
    // Each section is a region named by its heading, holding its own controls.
    expect(
      within(screen.getByRole('region', { name: '模型' })).getByRole('button', { name: '新增' }),
    ).toBeInTheDocument();
    expect(
      within(screen.getByRole('region', { name: '连接' })).getByRole('button', {
        name: '连接并保存',
      }),
    ).toBeInTheDocument();
    expect(
      within(screen.getByRole('region', { name: '配置管理' })).getByRole('button', {
        name: '导入配置',
      }),
    ).toBeInTheDocument();
  });

  it('marks the active model in the saved list', () => {
    render(<ModelSettings state={profiles()} onSave={vi.fn()} />);
    const saved = within(screen.getByRole('region', { name: '模型' })).getByRole('combobox');
    const options = within(saved)
      .getAllByRole('option')
      .map((option) => option.textContent);
    expect(options.find((option) => option?.startsWith('本地模型'))).toMatch(/ · 当前使用$/);
    expect(options.find((option) => option?.startsWith('工作模型'))).not.toMatch(/当前使用/);
  });

  it('ends with About as a section of the settings page', async () => {
    const excel: HostBridge = {
      host: 'excel',
      mode: 'office',
      capabilities: { read: true, replace: false, insert: false, formula: true, slides: false },
      readSelection: vi.fn(),
      prepareWrite: vi.fn(),
    };
    const user = userEvent.setup();
    render(<App officeBridge={excel} />);
    await user.click(screen.getByRole('button', { name: '更多选项' }));
    await user.click(screen.getByRole('menuitem', { name: '模型设置' }));
    const about = screen.getByRole('region', { name: '关于' });
    expect(about).toHaveClass('settings-section');
    expect(within(about).getByText(/^TrioBridge AI /)).toBeInTheDocument();
  });
});
