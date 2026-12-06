import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  applyTheme,
  followOfficeTheme,
  followSystemTheme,
  officeTheme,
  themeFromColor,
} from '../src/shell/theme';

const root = document.documentElement;

afterEach(() => {
  delete root.dataset.theme;
  vi.unstubAllGlobals();
});

/** A `prefers-color-scheme: dark` query whose answer the test can change. */
function stubSystemTheme(dark: boolean) {
  const listeners = new Set<() => void>();
  const query = {
    matches: dark,
    addEventListener: (_type: string, listener: () => void) => listeners.add(listener),
    removeEventListener: (_type: string, listener: () => void) => listeners.delete(listener),
  };
  vi.stubGlobal(
    'matchMedia',
    vi.fn(() => query),
  );
  return {
    change(next: boolean) {
      query.matches = next;
      listeners.forEach((listener) => listener());
    },
  };
}

describe('theme', () => {
  it('reads light and dark from a colour', () => {
    expect(themeFromColor('#262626')).toBe('dark');
    expect(themeFromColor('#000')).toBe('dark');
    expect(themeFromColor('#FFFFFF')).toBe('light');
    expect(themeFromColor('#f3f3f3')).toBe('light');
    expect(themeFromColor('red')).toBeUndefined();
  });

  it("prefers Office's isDarkTheme", () => {
    const office = {
      context: { officeTheme: { isDarkTheme: true, bodyBackgroundColor: '#ffffff' } },
    };
    expect(officeTheme(office)).toBe('dark');
  });

  it('falls back to the body colour, then to light without Office theme information', () => {
    expect(officeTheme({ context: { officeTheme: { bodyBackgroundColor: '#1f1f1f' } } })).toBe(
      'dark',
    );
    expect(officeTheme({ context: {} })).toBeUndefined();
    const throwing = {
      context: Object.defineProperty({}, 'officeTheme', {
        get() {
          throw new Error('Not supported on this build');
        },
      }),
    };
    expect(officeTheme(throwing)).toBeUndefined();
    const stop = followOfficeTheme(throwing);
    expect(root.dataset.theme).toBe('light');
    stop();
  });

  it('follows the system theme and its changes', () => {
    const system = stubSystemTheme(true);
    const stop = followSystemTheme();
    expect(root.dataset.theme).toBe('dark');
    system.change(false);
    expect(root.dataset.theme).toBe('light');
    stop();
    system.change(true);
    expect(root.dataset.theme).toBe('light');
  });

  it("re-reads Office's theme when the pane regains focus", () => {
    const theme = { isDarkTheme: false };
    const stop = followOfficeTheme({ context: { officeTheme: theme } });
    expect(root.dataset.theme).toBe('light');
    theme.isDarkTheme = true;
    window.dispatchEvent(new Event('focus'));
    expect(root.dataset.theme).toBe('dark');
    stop();
    theme.isDarkTheme = false;
    window.dispatchEvent(new Event('focus'));
    expect(root.dataset.theme).toBe('dark');
  });

  it('sets the theme on the root', () => {
    applyTheme('dark');
    expect(root.dataset.theme).toBe('dark');
  });
});
