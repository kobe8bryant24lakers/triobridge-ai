import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { act, render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import App from '../src/App';
import { ModelSettings } from '../src/components/ModelSettings';
import type { SharedProfileState } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';

// offline/verify-ui.mjs drives the packaged window in CI. Keep what it looks for real.
const verifier = readFileSync(join(__dirname, '..', 'offline', 'verify-ui.mjs'), 'utf8');
const found = (pattern: RegExp) => [...verifier.matchAll(pattern)].map((match) => match[1]);

const excel: HostBridge = {
  host: 'excel',
  mode: 'office',
  capabilities: { read: true, replace: false, insert: false, formula: true, slides: false },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
};

beforeEach(() => {
  // The packaged window opens 1000px wide, so it has the desktop top bar.
  vi.stubGlobal('matchMedia', (media: string) => ({
    media,
    matches: true,
    addEventListener: () => {},
    removeEventListener: () => {},
  }));
});
afterEach(() => {
  act(() => setUiLanguage('zh-CN'));
  vi.unstubAllGlobals();
});

it('the installer UI check finds every class, heading and button it names', async () => {
  const user = userEvent.setup();
  render(<App officeBridge={excel} />);
  for (const name of found(/querySelector\('\.([a-zA-Z0-9_-]+)'\)/g))
    expect(document.querySelector('.' + name), `.${name}`).not.toBeNull();
  // The window's name in Chinese is written once there, for the first start and the second.
  const headings = found(/^ {2}excel: '([^']+)'/gm);
  expect(headings).toHaveLength(1);
  expect(screen.getByRole('heading', { name: headings[0] })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: /Switch interface language/ })).toBeEnabled();
  await user.click(screen.getByRole('button', { name: '模型设置' }));
  expect(screen.getByRole('button', { name: '返回工作台' })).toBeInTheDocument();

  act(() => setUiLanguage('en'));
  await user.click(screen.getByRole('button', { name: 'Back to workbench' }));
  for (const name of found(/getByRole\('heading', \{ name: '(Excel [^']+)'/g))
    expect(screen.getByRole('heading', { name }), name).toBeInTheDocument();
  await user.click(screen.getByRole('button', { name: 'Model settings' }));
  for (const name of found(/getByRole\('button', \{ name: '(Back to [^']+)'/g))
    expect(screen.getByRole('button', { name }), name).toBeInTheDocument();
});

it.each([
  ['the first model', false, '连接并开始'],
  ['a later one', true, '连接并保存'],
])('the installer UI check finds every field it fills for %s', async (_, later, connect) => {
  const user = userEvent.setup();
  const state: SharedProfileState = {
    mode: 'shared',
    revision: 1,
    activeId: later ? 'first' : '',
    connection: 'ready',
    legacyAvailable: false,
    profiles: later
      ? [
          {
            kind: 'shared',
            id: 'first',
            name: 'first',
            baseUrl: 'http://127.0.0.1:8012/v1',
            model: 'first',
            timeoutSeconds: 60,
            hasKey: false,
            revision: 1,
          },
        ]
      : [],
  };
  const actions = { upsert: vi.fn() } as unknown as Parameters<
    typeof ModelSettings
  >[0]['sharedActions'];
  render(<ModelSettings state={state} onSave={vi.fn()} sharedActions={actions} />);
  const names = (query: string) =>
    found(new RegExp(`${query}'([^']+)', (?:\\{ )?exact`, 'g')).filter(
      (name, i, all) => all.indexOf(name) === i,
    );
  if (later) await user.click(screen.getByRole('button', { name: '新增' }));
  const [local, ...others] = names("getByRole\\('radio', \\{ name: ");
  expect(others).toEqual([]);
  await user.click(screen.getByRole('radio', { name: local }));
  await user.click(screen.getByRole('button', { name: '高级设置' }));
  const labels = names('getByLabel\\(');
  expect(labels).toEqual(['模型 ID', 'API Base URL', '服务名称', 'API Key', '接口格式']);
  for (const label of labels) expect(screen.getByLabelText(label), label).toBeInTheDocument();
  expect(verifier).toContain(`name: '${connect}'`);
  expect(screen.getByRole('button', { name: connect })).toBeEnabled();
});
