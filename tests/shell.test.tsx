import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import { APP_VERSION } from '../src/core/version';
import type { HostBridge, HostKind } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { openOverflow, openPage } from './helpers/shell';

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

afterEach(() => {
  setUiLanguage('zh-CN');
  vi.unstubAllGlobals();
});

const language = () => screen.getByRole('menuitem', { name: /Switch interface language/ });

describe('app shell', () => {
  it('inside Office the header has no app buttons', async () => {
    const user = userEvent.setup();
    render(<App officeBridge={officeBridge('excel')} />);
    await openOverflow(user);
    expect(screen.queryByRole('menuitemradio', { name: 'Excel' })).not.toBeInTheDocument();
    for (const name of ['Word', 'Excel', 'PowerPoint'])
      expect(screen.queryByRole('button', { name })).not.toBeInTheDocument();
  });

  it('the browser demo lists the apps in the overflow menu', async () => {
    const user = userEvent.setup();
    render(<App />);
    await openOverflow(user);
    expect(screen.getByRole('menuitemradio', { name: 'Word' })).toHaveAttribute(
      'aria-checked',
      'true',
    );
    await user.click(screen.getByRole('menuitemradio', { name: 'Excel' }));
    await openOverflow(user);
    expect(screen.getByRole('menuitemradio', { name: 'Excel' })).toHaveAttribute(
      'aria-checked',
      'true',
    );
  });

  it('keeps full page names', async () => {
    const user = userEvent.setup();
    render(<App />);
    await openOverflow(user);
    for (const name of ['模型设置', '使用指南'])
      expect(screen.getByRole('menuitem', { name })).toBeInTheDocument();
  });

  it('the navigation lists Settings and Guide, and no Chat', async () => {
    const user = userEvent.setup();
    render(<App />);
    // The pane's menu.
    await openOverflow(user);
    expect(screen.getByRole('menuitem', { name: '模型设置' })).toBeInTheDocument();
    expect(screen.getByRole('menuitem', { name: '使用指南' })).toBeInTheDocument();
    expect(screen.queryByRole('menuitem', { name: '对话模式' })).toBeNull();
    await user.keyboard('{Escape}');
    act(() => setUiLanguage('en'));
    await openOverflow(user);
    expect(screen.getByRole('menuitem', { name: 'Model settings' })).toBeInTheDocument();
    expect(screen.getByRole('menuitem', { name: 'User guide' })).toBeInTheDocument();
    expect(screen.queryByRole('menuitem', { name: 'Chat' })).toBeNull();
  });

  it('the top bar lists Settings and Guide, and no Chat', () => {
    // From 960px the pages are buttons in the top bar.
    vi.stubGlobal('matchMedia', (media: string) => ({
      media,
      matches: true,
      addEventListener: () => {},
      removeEventListener: () => {},
    }));
    render(<App />);
    const banner = screen.getByRole('banner');
    for (const name of ['模型设置', '使用指南'])
      expect(within(banner).getByRole('button', { name })).toBeInTheDocument();
    expect(within(banner).queryByRole('button', { name: '对话模式' })).toBeNull();
    act(() => setUiLanguage('en'));
    for (const name of ['Model settings', 'User guide'])
      expect(within(banner).getByRole('button', { name })).toBeInTheDocument();
    expect(within(banner).queryByRole('button', { name: 'Chat' })).toBeNull();
  });

  it('toggles the interface language in one tap', async () => {
    const user = userEvent.setup();
    render(<App />);
    await openOverflow(user);
    expect(language()).toHaveTextContent('English');
    await user.click(language());
    expect(document.documentElement.lang).toBe('en');
    await openOverflow(user);
    expect(language()).toHaveTextContent('中文');
    for (const name of ['Model settings', 'User guide'])
      expect(screen.getByRole('menuitem', { name })).toBeInTheDocument();
    await user.click(language());
    expect(document.documentElement.lang).toBe('zh-CN');
  });

  it('other pages show back and title, not the task switcher', async () => {
    const user = userEvent.setup();
    render(<App />);
    await openPage(user, '模型设置');
    const header = screen.getByRole('banner');
    expect(within(header).getByText('模型设置')).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: /^(任务：|当前模型：)/ })).not.toBeInTheDocument();
    await user.click(within(header).getByRole('button', { name: '返回工作台' }));
    expect(screen.getByRole('button', { name: '修改方式：先问我' })).toBeInTheDocument();
    expect(within(screen.getByRole('banner')).queryByText('模型设置')).not.toBeInTheDocument();
  });

  it('page and app items are disabled while busy', async () => {
    localStorage.setItem(
      'triobridge.profiles.v1',
      JSON.stringify({
        version: 1,
        activeId: 'pending',
        profiles: [
          {
            id: 'pending',
            name: 'Pending',
            baseUrl: 'https://example.test/v1',
            model: 'pending',
            apiKey: '',
            rememberKey: false,
            timeoutSeconds: 60,
          },
        ],
      }),
    );
    vi.stubGlobal(
      'fetch',
      vi.fn(() => new Promise<Response>(() => {})),
    );
    const user = userEvent.setup();
    render(<App />);
    await user.click(screen.getByRole('button', { name: '校对全文' }));
    await screen.findByRole('button', { name: '停止' });
    await openOverflow(user);
    for (const name of ['模型设置', '使用指南'])
      expect(screen.getByRole('menuitem', { name })).toHaveAttribute('aria-disabled', 'true');
    for (const name of ['Word', 'Excel', 'PowerPoint'])
      expect(screen.getByRole('menuitemradio', { name })).toHaveAttribute('aria-disabled', 'true');
    expect(language()).not.toHaveAttribute('aria-disabled');
    localStorage.removeItem('triobridge.profiles.v1');
  });

  it('shows the version under Settings › About', async () => {
    const user = userEvent.setup();
    render(<App />);
    await openPage(user, '模型设置');
    expect(screen.getByRole('heading', { name: '关于' })).toBeInTheDocument();
    expect(screen.getByText('TrioBridge AI 0.22.0')).toBeInTheDocument();
    const pkg = JSON.parse(readFileSync(join(__dirname, '..', 'package.json'), 'utf8'));
    expect(APP_VERSION).toBe(pkg.version);
  });

  it('states demo mode once on the workbench', () => {
    render(<App />);
    expect(screen.queryByText('浏览器演示')).not.toBeInTheDocument();
    expect(screen.queryByText('交互演示')).not.toBeInTheDocument();
    expect(screen.queryByText(/演示模式不会向模型发送内容/)).not.toBeInTheDocument();
    expect(screen.getAllByText(/演示模式：/)).toHaveLength(1);
    expect(screen.getByRole('button', { name: '校对全文' })).toBeInTheDocument();
  });

  it('keeps the demo result provenance', async () => {
    const user = userEvent.setup();
    render(<App />);
    await user.click(screen.getByRole('button', { name: '校对全文' }));
    expect(await screen.findByText('固定演示内容，未调用模型。')).toBeInTheDocument();
  });
});
