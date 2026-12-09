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
// Two-column slides whose headings sit at the 32-character limit, drawn as layout "fit": they
// must fit their boxes without shrinking.
const fitDeck: DeckContent = {
  title: '',
  slides: (english
    ? [
        ['Allow more time for group drills', 'Send review notes after sessions'],
        ['Extended practice for every team', 'Shared answers and a feedback form'.slice(0, 32)],
      ]
    : [
        [
          '下次活动延长小组练习时间并调整分组方式，让每位学员都有充分的练习机会'.slice(0, 32),
          '活动结束后统一发送复习材料与练习答案，并在一周后收集学员的反馈意见表'.slice(0, 32),
        ],
      ]
  ).map(([left, right]) => ({
    title: english ? 'Two changes for the next workshop' : '下一次工作坊的两项调整',
    layout: 'twoColumn' as const,
    columns: [
      { heading: left, bullets: english ? ['Fifteen more minutes'] : ['每组多 15 分钟'] },
      { heading: right, bullets: english ? ['Sent the same day'] : ['活动当天发送'] },
    ],
    notes: '',
    sources: [],
  })),
};
// The stress deck's two-column slide holds both headings and both lists at their limits: the
// lists still shrink there, as they did before, but the headings must not.
const fullColumns: DeckContent = {
  title: '',
  slides: stressDecks[language].slides.filter((s) => s.layout === 'twoColumn'),
};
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
    {[
      ...newDecks.map(([deck, content, theme]) => ['new', deck, content, theme] as const),
      ['fit', `fit-${language}`, fitDeck, DEFAULT_THEME] as const,
      ['fit', `fit-full-${language}`, fullColumns, DEFAULT_THEME] as const,
    ].flatMap(([group, deck, content, theme]) =>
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
          // In the "fit" group the column headings are measured apart from the lists they share a
          // name with, so a list that shrinks at its limit cannot hide a heading that shrinks.
          const headings = new Set(group === 'fit' ? page.columns?.map((col) => col.heading) : []);
          const names = scene.elements.flatMap((e) =>
            e.kind === 'text' ? [headings.has(e.text) ? 'Column heading' : e.name] : [],
          );
          return (
            <section
              key={`${deck}-${sizeName}-${index}`}
              data-layout={group}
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
                label={`${deck} ${sizeName} ${index + 1} ${group}`}
              />
            </section>
          );
        }),
      ),
    )}
  </main>,
);
