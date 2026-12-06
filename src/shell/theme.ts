// The workbench's light or dark theme. Inside Office it follows Office's theme; elsewhere
// (the browser demo and the standalone window) it follows the system's. Previews opt out
// with data-theme="light" on their own element.

export type Theme = 'light' | 'dark';

interface OfficeLike {
  context?: { officeTheme?: unknown };
}

/** Light or dark for a `#rgb` or `#rrggbb` colour, by its relative luminance. */
export function themeFromColor(color: string): Theme | undefined {
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(color.trim())?.[1];
  if (!hex) return undefined;
  const full = hex.length === 3 ? [...hex].map((c) => c + c).join('') : hex;
  const [r, g, b] = [0, 2, 4].map((i) => {
    const channel = parseInt(full.slice(i, i + 2), 16) / 255;
    return channel <= 0.03928 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b < 0.4 ? 'dark' : 'light';
}

/**
 * Office's theme: `isDarkTheme` where Office reports it, else the luminance of the body
 * background. Undefined where Office says nothing, including builds that throw.
 */
export function officeTheme(
  office: OfficeLike | undefined = (globalThis as { Office?: OfficeLike }).Office,
): Theme | undefined {
  try {
    const theme = office?.context?.officeTheme as
      { isDarkTheme?: unknown; bodyBackgroundColor?: unknown } | undefined;
    if (!theme) return undefined;
    if (typeof theme.isDarkTheme === 'boolean') return theme.isDarkTheme ? 'dark' : 'light';
    return typeof theme.bodyBackgroundColor === 'string'
      ? themeFromColor(theme.bodyBackgroundColor)
      : undefined;
  } catch {
    return undefined;
  }
}

export function applyTheme(theme: Theme, root: HTMLElement = document.documentElement): void {
  root.dataset.theme = theme;
}

/** Follows `prefers-color-scheme`, now and as it changes. Returns a function that stops. */
export function followSystemTheme(): () => void {
  const query =
    typeof window.matchMedia === 'function'
      ? window.matchMedia('(prefers-color-scheme: dark)')
      : undefined;
  const update = () => applyTheme(query?.matches ? 'dark' : 'light');
  update();
  query?.addEventListener?.('change', update);
  return () => query?.removeEventListener?.('change', update);
}

/**
 * Follows Office's theme, light when Office says nothing. Word, Excel and PowerPoint raise
 * no theme-change event (OfficeThemeChanged is Outlook's), so the theme is read again
 * whenever the pane regains focus or becomes visible. Returns a function that stops.
 */
export function followOfficeTheme(office?: OfficeLike): () => void {
  const update = () => applyTheme(officeTheme(office) ?? 'light');
  const onVisible = () => {
    if (document.visibilityState === 'visible') update();
  };
  update();
  window.addEventListener('focus', update);
  document.addEventListener('visibilitychange', onVisible);
  return () => {
    window.removeEventListener('focus', update);
    document.removeEventListener('visibilitychange', onVisible);
  };
}
