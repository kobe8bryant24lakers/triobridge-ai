import { createRoot } from 'react-dom/client';
import { SceneCanvas } from '../../../src/components/SlideCanvas';
import { setUiLanguage } from '../../../src/i18n';
import { DEFAULT_THEME, STANDARD, WIDE } from '../../../src/presentation/render';
import { layoutSlide, sectionNumber } from '../../../src/presentation/slide-scene';
import type { DeckContent, PresentationTheme } from '../../../src/presentation/types';
import { renderContext, renderDeckFixture } from '../../render-fixture';
import { stressDecks, stressNewTypes } from '../../render-stress-fixture';
import { legacyLayoutSlide } from './legacy-slide-scene';
import '../../../src/styles.css';

// Draws every fixture slide with today's layout and with the frozen pre-change layout, at both
// page sizes, so tests/e2e/layout-overflow.spec.ts can compare how much text each one shrinks.
// The new slide types, which the frozen layout cannot draw, are drawn once as layout "new".
const english = new URLSearchParams(location.search).get('lang') === 'en';
setUiLanguage(english ? 'en' : 'zh-CN');
const decks: Record<string, DeckContent> = english
  ? { 'stress-en': stressDecks.en }
  : { fixture: renderDeckFixture, 'stress-zh': stressDecks.zh };
const layouts = { legacy: legacyLayoutSlide, current: layoutSlide };
const sizes = { wide: WIDE, standard: STANDARD };
const newTypes: Record<string, DeckContent> = english
  ? { 'new-en': stressNewTypes.en }
  : { 'new-zh': stressNewTypes.zh };
// The bold and minimal styles redraw covers, closing and section slides and the 3c-1 types; each
// is drawn in both styles too.
const language = english ? 'en' : 'zh';
const styledSlides = [
  ...stressDecks[language].slides.filter((s) => s.layout === 'cover' || s.layout === 'closing'),
  ...stressNewTypes[language].slides,
];
const newDecks: [string, DeckContent, PresentationTheme][] = [
  ...Object.entries(newTypes).map(([deck, content]): [string, DeckContent, PresentationTheme] => [
    deck,
    content,
    DEFAULT_THEME,
  ]),
  ...(['bold', 'minimal'] as const).map((style): [string, DeckContent, PresentationTheme] => [
    `style-${style}-${language}`,
    { title: '', slides: styledSlides },
    { ...DEFAULT_THEME, style },
  ]),
];

createRoot(document.getElementById('root')!).render(
  <main style={{ display: 'grid', gridTemplateColumns: 'repeat(2, 360px)', gap: 12 }}>
    {Object.entries(decks).flatMap(([deck, content]) =>
      Object.entries(sizes).flatMap(([sizeName, size]) =>
        content.slides.flatMap((page, index) =>
          Object.entries(layouts).map(([layout, lay]) => {
            const scene = lay(
              page,
              index,
              content.slides.length,
              renderContext,
              DEFAULT_THEME,
              size,
            );
            // The canvas draws one .slide-canvas-text per text element, in scene order.
            const names = scene.elements.flatMap((e) => (e.kind === 'text' ? [e.name] : []));
            return (
              <section
                key={`${deck}-${sizeName}-${index}-${layout}`}
                data-layout={layout}
                data-deck={deck}
                data-size={sizeName}
                data-slide={index + 1}
                data-names={names.join(',')}
              >
                <SceneCanvas
                  scene={scene}
                  page={page}
                  context={renderContext}
                  theme={DEFAULT_THEME}
                  size={size}
                  label={`${deck} ${sizeName} ${index + 1} ${layout}`}
                />
              </section>
            );
          }),
        ),
      ),
    )}
    {newDecks.flatMap(([deck, content, theme]) =>
      Object.entries(sizes).flatMap(([sizeName, size]) =>
        content.slides.map((page, index) => {
          const scene = layoutSlide(
            page,
            index,
            content.slides.length,
            renderContext,
            theme,
            size,
            sectionNumber(content.slides, index),
          );
          const names = scene.elements.flatMap((e) => (e.kind === 'text' ? [e.name] : []));
          return (
            <section
              key={`${deck}-${sizeName}-${index}`}
              data-layout="new"
              data-deck={deck}
              data-size={sizeName}
              data-slide={index + 1}
              data-names={names.join(',')}
            >
              <SceneCanvas
                scene={scene}
                page={page}
                context={renderContext}
                theme={theme}
                size={size}
                label={`${deck} ${sizeName} ${index + 1} new`}
              />
            </section>
          );
        }),
      ),
    )}
  </main>,
);
