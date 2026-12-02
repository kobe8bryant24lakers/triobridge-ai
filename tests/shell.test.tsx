import { afterEach, describe, expect, it, vi } from 'vitest';
import { render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import type { HostBridge, HostKind } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';

function officeBridge(host: HostKind): HostBridge {
  return {
    host,
    mode: 'office',
    capabilities: {
      read: true,
      replace: host === 'word',
      insert: host !== 'excel',
      formula: host === 'excel',
      slides: false,
    },
    readSelection: vi.fn(),
    prepareWrite: vi.fn(),
  };
}

afterEach(() => setUiLanguage('zh-CN'));

describe('app shell', () => {
  it('renders the current app as a label instead of host buttons inside Office', () => {
    render(<App officeBridge={officeBridge('excel')} />);
    for (const name of ['Word', 'Excel', 'PowerPoint'])
      expect(screen.queryByRole('button', { name })).not.toBeInTheDocument();
    expect(screen.getByText('当前应用：').closest('.app-current')).toHaveTextContent('Excel');
  });

  it('keeps host buttons in the browser demo', () => {
    render(<App />);
    expect(screen.getByRole('button', { name: 'Excel' })).toBeInTheDocument();
    expect(document.querySelector('.app-current')).toBeNull();
  });

  it('keeps full nav names with short visible labels', () => {
    render(<App />);
    for (const [name, short] of [
      ['工作台', '工作台'],
      ['对话模式', '对话'],
      ['模型设置', '设置'],
      ['使用指南', '指南'],
    ])
      expect(screen.getByRole('button', { name }).textContent?.trim()).toBe(short);
  });

  it('toggles the interface language in one tap', async () => {
    const user = userEvent.setup();
    render(<App />);
    const toggle = () => screen.getByRole('button', { name: /Switch interface language/ });
    expect(toggle()).toHaveTextContent('English');
    await user.click(toggle());
    expect(document.documentElement.lang).toBe('en');
    expect(toggle()).toHaveTextContent('中文');
    expect(screen.getByRole('button', { name: 'Model Settings' }).textContent?.trim()).toBe(
      'Settings',
    );
    expect(screen.getByRole('button', { name: 'Chat' })).toBeInTheDocument();
    await user.click(toggle());
    expect(document.documentElement.lang).toBe('zh-CN');
  });

  it('states demo mode once on the workbench', () => {
    render(<App />);
    expect(screen.queryByText('浏览器演示')).not.toBeInTheDocument();
    expect(screen.queryByText('交互演示')).not.toBeInTheDocument();
    expect(screen.queryByText(/演示模式不会向模型发送内容/)).not.toBeInTheDocument();
    expect(screen.getAllByText(/演示模式：/)).toHaveLength(1);
    expect(screen.getByRole('button', { name: '生成预览' })).toBeInTheDocument();
  });

  it('keeps the demo result provenance', async () => {
    const user = userEvent.setup();
    render(<App />);
    await user.click(screen.getByRole('button', { name: '读取示例选区' }));
    await user.click(screen.getByRole('button', { name: '生成预览' }));
    expect(await screen.findByText('固定演示样例 · 未调用 AI')).toBeInTheDocument();
  });
});
