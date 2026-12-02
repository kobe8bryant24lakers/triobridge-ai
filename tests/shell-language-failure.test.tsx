import { afterEach, expect, it, vi } from 'vitest';
import { render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import App from '../src/App';
import { setUiLanguage } from '../src/i18n';

// Saving the shared language preference fails, as when the local service is unreachable.
vi.mock('../src/core/profile-store', async (original) => {
  const actual = await original<typeof import('../src/core/profile-store')>();
  const { setUiLanguage: apply } = await import('../src/i18n');
  return {
    ...actual,
    createProfileController: (...args: Parameters<typeof actual.createProfileController>) => {
      const controller = actual.createProfileController(...args);
      controller.chooseLanguage = async (next) => {
        apply(next);
        throw new Error('The local service is unavailable.');
      };
      return controller;
    },
  };
});

afterEach(() => setUiLanguage('zh-CN'));

it('still switches language when saving the shared preference fails', async () => {
  const user = userEvent.setup();
  render(<App />);
  await user.click(screen.getByRole('button', { name: /Switch interface language/ }));
  expect(document.documentElement.lang).toBe('en');
  expect(await screen.findByText(/Check the local service/)).toBeInTheDocument();
  expect(screen.getByRole('button', { name: /Switch interface language/ })).toBeEnabled();
});
