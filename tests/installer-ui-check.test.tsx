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

it('the installer UI check finds every heading and button it names', async () => {
  const user = userEvent.setup();
  render(<App officeBridge={excel} />);
  // The window's names in Chinese are written once there.
  const [heading, ...others] = found(/ excel: '([^']+ 工作台)'/g);
  expect(others).toEqual([]);
  expect(screen.getByRole('heading', { name: heading })).toBeInTheDocument();
  expect(screen.getByRole('button', { name: /Switch interface language/ })).toBeEnabled();
  await user.click(screen.getByRole('button', { name: '模型设置' }));
  expect(screen.getByRole('button', { name: '返回工作台' })).toBeInTheDocument();
  for (const name of ['模型设置', '返回工作台'])
    expect(found(/page\.(?:see|click)\('button', '([^']+)'/g)).toContain(name);

  act(() => setUiLanguage('en'));
  await user.click(screen.getByRole('button', { name: 'Back to workbench' }));
  const english = found(/page\.see\('heading', '(Excel [^']+)'/g);
  expect(english).toHaveLength(1);
  expect(screen.getByRole('heading', { name: english[0] })).toBeInTheDocument();
  await user.click(screen.getByRole('button', { name: 'Model settings' }));
  const back = found(/page\.see\('button', '(Back to [^']+)'/g);
  expect(back).toHaveLength(1);
  expect(screen.getByRole('button', { name: back[0] })).toBeInTheDocument();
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
  const names = (pattern: RegExp) => [...new Set(found(pattern))];
  if (later) await user.click(screen.getByRole('button', { name: '新增' }));
  const [local, ...others] = names(/page\.click\('radio', '([^']+)'/g);
  expect(others).toEqual([]);
  await user.click(screen.getByRole('radio', { name: local }));
  await user.click(screen.getByRole('button', { name: '高级设置' }));
  const labels = [
    ...names(/page\.fill\('([^']+)'/g),
    ...names(/page\.see\('field', '([^']+)'/g).filter((name) => name !== '输入要求'),
  ];
  expect([...new Set(labels)].sort()).toEqual(
    ['模型 ID', 'API Base URL', '服务名称', 'API Key', '接口格式'].sort(),
  );
  for (const label of labels) expect(screen.getByLabelText(label), label).toBeInTheDocument();
  expect(verifier).toContain(`page.click('button', '${connect}')`);
  expect(screen.getByRole('button', { name: connect })).toBeEnabled();
});
