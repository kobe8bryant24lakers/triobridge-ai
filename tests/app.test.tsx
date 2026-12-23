import { describe, it, expect } from 'vitest';
import { render, screen } from '@testing-library/react';
import { StrictMode } from 'react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import { chooseService, openAdvanced, openPage } from './helpers/shell';

describe('workflow boundaries', () => {
  it('does not auto-read or generate when the app is opened', async () => {
    render(<App />);
    // Nothing is read before Send: the starters wait and there is no conversation yet.
    expect(screen.getByRole('textbox', { name: '输入要求' })).toHaveValue('');
    expect(screen.queryByRole('log', { name: '对话记录' })).not.toBeInTheDocument();
    expect(screen.getByRole('button', { name: '发送' })).toBeDisabled();
    await userEvent.click(screen.getByRole('button', { name: '改写润色' }));
    expect(await screen.findByRole('button', { name: /^选区 · / })).toBeInTheDocument();
  });
  it('saves a model and exposes validation without leaking keys to export', async () => {
    const user = userEvent.setup();
    render(<App />);
    await openPage(user, '模型设置');
    await chooseService(user, '其他兼容服务');
    await user.type(screen.getByLabelText('API Base URL'), 'https://example.test/v1');
    await user.type(screen.getByLabelText('模型 ID'), 'my-model');
    await user.type(screen.getByLabelText('API Key'), 'test-private-key');
    await openAdvanced(user);
    await user.type(screen.getByLabelText('服务名称'), 'My model');
    await user.click(screen.getByRole('button', { name: '仅保存配置' }));
    expect(await screen.findByText('模型配置已保存，可返回工作台开始使用。')).toBeInTheDocument();
    expect(localStorage.getItem('triobridge.profiles.v1')).not.toContain('test-private-key');
  });
  it('works under React StrictMode cleanup and remount probes', async () => {
    render(
      <StrictMode>
        <App />
      </StrictMode>,
    );
    await userEvent.click(screen.getByRole('button', { name: '改写润色' }));
    expect(await screen.findByText('固定演示样例 · 未调用 AI')).toBeInTheDocument();
  });
});
