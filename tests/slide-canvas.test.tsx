import { beforeAll, describe, expect, it, vi } from 'vitest';
import { act, render, screen } from '@testing-library/react';
import { useState } from 'react';
import { SlideCanvas } from '../src/components/SlideCanvas';
import { layoutSlide } from '../src/presentation/slide-scene';
import { DEFAULT_THEME, WIDE } from '../src/presentation/render';
import { setUiLanguage } from '../src/i18n';
import type { DeckSlide } from '../src/presentation/types';
import type { ArtSlide } from '../src/presentation/template-art';
import { renderContext, renderDeckFixture } from './render-fixture';

// Count layout work so the memoization test can see when a canvas re-draws.
vi.mock('../src/presentation/slide-scene', async (original) => {
  const actual = await original<typeof import('../src/presentation/slide-scene')>();
  return { ...actual, layoutSlide: vi.fn(actual.layoutSlide) };
});

const slides = renderDeckFixture.slides;
const twoColumn = slides.find((s) => s.layout === 'twoColumn')!;
const image = slides.find((s) => s.layout === 'image' && s.bullets?.length)!;
const canvas = (page: DeckSlide, props: Partial<Parameters<typeof SlideCanvas>[0]> = {}) => (
  <SlideCanvas
    page={page}
    index={3}
    total={slides.length}
    context={renderContext}
    theme={DEFAULT_THEME}
    size={WIDE}
    label="第 4 页预览"
    {...props}
  />
);

beforeAll(() => setUiLanguage('zh-CN'));

describe('slide canvas', () => {
  it("draws a slide's text once, positioned from its scene", () => {
    render(canvas(twoColumn));
    expect(screen.getAllByText('现状')).toHaveLength(1);
    const box = screen.getByText('现状').closest('.slide-canvas-text') as HTMLElement;
    expect(box.style.left).toMatch(/px$/);
    expect(screen.getByRole('figure', { name: '第 4 页预览' })).toBeInTheDocument();
  });

  it('exposes the slide title as a heading only when asked', () => {
    const { unmount } = render(canvas(twoColumn, { titleHeading: true }));
    expect(screen.getByRole('heading', { name: '服务改进已见效', level: 3 })).toBeInTheDocument();
    unmount();
    render(canvas(twoColumn));
    expect(screen.queryByRole('heading')).not.toBeInTheDocument();
  });

  it('adds no text nodes when decorative', () => {
    const { container } = render(canvas(twoColumn, { decorative: true }));
    expect(container.textContent).toBe('');
    expect(container.querySelectorAll('[data-text]').length).toBeGreaterThan(0);
    expect(container.querySelector('figure')).toHaveAttribute('aria-hidden', 'true');
  });

  it('marks slides the export would refuse and can list why', () => {
    const missing = { ...renderContext, materials: [renderContext.materials[0]] };
    const { container } = render(canvas(image, { context: missing, showProblems: true }));
    expect(container.querySelector('.slide-canvas-problem')).not.toBeNull();
    expect(screen.getByText(/图片已不可用/, { selector: 'li' })).toBeInTheDocument();
  });

  it('draws a list as one shrinkable box of list items', () => {
    const bullets = slides.find((s) => s.layout === 'bullets')!;
    const { container, unmount } = render(canvas(bullets));
    const list = container.querySelector('.slide-canvas-text ul') as HTMLElement;
    expect([...list.querySelectorAll('li')].map((li) => li.textContent)).toEqual(bullets.bullets);
    expect(list.closest('.slide-canvas-text')).toHaveAttribute('data-size');
    unmount();
    const decorative = render(canvas(bullets, { decorative: true }));
    expect(decorative.container.textContent).toBe('');
    expect(decorative.container.querySelectorAll('li [data-text]')).toHaveLength(3);
  });

  it("draws a template's background and art under the slide", () => {
    const art: ArtSlide = {
      background: { kind: 'picture', data: 'data:image/png;base64,AAAA' },
      elements: [
        {
          kind: 'image',
          box: { x: 11.7, y: 0.17, w: 1.3, h: 0.5 },
          data: 'data:image/png;base64,BBBB',
        },
        { kind: 'rect', box: { x: 0, y: 7, w: 13.33, h: 0.5 }, fill: '0F4C81' },
      ],
    };
    const { container } = render(canvas(twoColumn, { art }));
    const layer = container.querySelector('.slide-canvas-art')!;
    expect(layer).toHaveAttribute('aria-hidden', 'true');
    expect(layer.querySelector('img')).toHaveAttribute('src', 'data:image/png;base64,BBBB');
    expect(
      layer.compareDocumentPosition(container.querySelector('.slide-canvas-text')!) &
        Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
    expect(
      (container.querySelector('.slide-canvas-stage') as HTMLElement).style.backgroundImage,
    ).toContain('data:image/png;base64,AAAA');
  });

  it('skips work when nothing changed', () => {
    const layout = vi.mocked(layoutSlide);
    let rerender!: () => void;
    let replacePage!: () => void;
    function Parent() {
      const [, setTick] = useState(0);
      const [page, setPage] = useState(twoColumn);
      rerender = () => setTick((n) => n + 1);
      replacePage = () => setPage({ ...page });
      return canvas(page);
    }
    render(<Parent />);
    const calls = layout.mock.calls.length;
    act(() => rerender());
    expect(layout.mock.calls.length).toBe(calls);
    act(() => replacePage());
    expect(layout.mock.calls.length).toBe(calls + 1);
  });
});
