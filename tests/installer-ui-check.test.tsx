import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { act, render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import App from '../src/App';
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
  expect(screen.getByRole('heading', { name: 'Excel 工作台' })).toBeInTheDocument();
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
