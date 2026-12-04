import { render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { ThemeDesigner } from '../src/components/ThemeDesigner';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { builtInThemes } from '../src/presentation/design-themes';
import { setUiLanguage } from '../src/i18n';

// Choosing classic, bold and minimal deck styles (piece 3c-2).
beforeEach(() => setUiLanguage('zh-CN'));

describe('deck styles in quick themes', () => {
  it("names each theme's style on its card and asks the model for one", async () => {
    const request = vi.fn(async () => JSON.stringify({ themes: builtInThemes() }));
    const runtime: PresentationRuntime = {
      busy: false,
      demo: false,
      notify: vi.fn(),
      run: async (_label, work) => work(new AbortController().signal),
      request,
      context: { materials: [], includeImages: false },
      modelStamp: 'x',
    };
    render(<ThemeDesigner runtime={runtime} samples={[{ title: '季度复盘' }]} onApply={vi.fn()} />);
    await userEvent.click(screen.getByRole('button', { name: '快速换主题' }));
    const card = (name: string) => screen.getByRole('radio', { name }).closest('label')!;
    expect(card('蓝色简报').textContent).toContain('经典');
    expect(card('夜间讲堂').textContent).toContain('醒目');
    expect(card('纸本阅读').textContent).toContain('简约');
    await userEvent.type(screen.getByLabelText('风格要求'), '稳重');
    await userEvent.click(screen.getByRole('button', { name: '按描述生成三套' }));
    const system = (request.mock.calls[0] as unknown[][])[0] as { content: string }[];
    expect(system[0].content).toContain('style');
  });
});
