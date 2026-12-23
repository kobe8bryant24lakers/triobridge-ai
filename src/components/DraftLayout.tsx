import { useState } from 'react';
import { PanelsTopLeft } from '../ui/icons';
import { t } from '../i18n';
import { arrangementName, suggestedArrangement } from '../presentation/layout-optimization';
import { SlideCanvas } from './SlideCanvas';
import { ToolSheet } from './presentation/ToolSheet';
import type { ArtSlide } from '../presentation/template-art';
import { WIDE } from '../presentation/render';
import type {
  DeckContent,
  MaterialContext,
  PageSize,
  PresentationTheme,
} from '../presentation/types';
export function DraftLayout({
  deck,
  currentPage = 0,
  busy,
  onApply,
  context,
  theme,
  size = WIDE,
  art,
}: {
  context: MaterialContext;
  theme: PresentationTheme;
  size?: PageSize;
  /** A template's art for content, cover and section slides, drawn under the reflowed slide. */
  art?: { content: ArtSlide; cover: ArtSlide; section: ArtSlide };
  deck: DeckContent;
  currentPage?: number;
  busy: boolean;
  onApply: (deck: DeckContent) => void;
}) {
  const [review, setReview] = useState<{ deck: DeckContent; page: number }>(),
    [chosen, setChosen] = useState<number[]>([]);
  const available = deck.slides.flatMap((s, i) => {
    const layout = suggestedArrangement(s);
    return layout && layout !== s.arrangement ? [{ i, layout }] : [];
  });
  const currentIsEligible = available.some(({ i }) => i === currentPage);
  const [previewPage, setPreviewPage] = useState(currentPage);
  const previewSlide = available.find((v) => v.i === previewPage);
  const visible = review?.deck === deck && review.page === currentPage;
  return (
    <section className="draft-layout">
      <button
        type="button"
        className="secondary"
        disabled={busy}
        aria-expanded={visible}
        onClick={() => {
          setReview(visible ? undefined : { deck, page: currentPage });
          setChosen(currentIsEligible ? [currentPage] : []);
          setPreviewPage(currentPage);
        }}
      >
        <PanelsTopLeft size={16} />
        {t('布局', 'Layout')}
      </button>
      {visible && (
        <ToolSheet>
          <p className="field-help">
            {!available.length
              ? t('当前版式没有可自动重排的页。', 'There are no eligible slides to reflow.')
              : currentIsEligible
                ? t(
                    `可单独重排第 ${currentPage + 1} 页，也可勾选其他页面一起应用。`,
                    `Reflow slide ${currentPage + 1} on its own or select additional slides.`,
                  )
                : t(
                    `第 ${currentPage + 1} 页沿用原版式。可勾选其他页面优化布局。`,
                    `Slide ${currentPage + 1} keeps its layout. Choose another slide to reflow.`,
                  )}
          </p>
          {available.length > 1 && (
            <button
              type="button"
              className="text-button"
              disabled={busy}
              onClick={() => {
                if (chosen.length === available.length) {
                  setChosen([]);
                } else {
                  setChosen(available.map((v) => v.i));
                  if (!previewSlide) setPreviewPage(available[0].i);
                }
              }}
            >
              {chosen.length === available.length
                ? t('清除选择', 'Clear selection')
                : t('选择全部可优化页', 'Select all eligible slides')}
            </button>
          )}
          {available.map(({ i, layout }) => (
            <label className="checkbox-label" key={i}>
              <input
                type="checkbox"
                disabled={busy}
                checked={chosen.includes(i)}
                onChange={(e) => {
                  setChosen(e.target.checked ? [...chosen, i] : chosen.filter((v) => v !== i));
                  if (e.target.checked) setPreviewPage(i);
                }}
              />
              <span>
                {i + 1}. {deck.slides[i].title} · {arrangementName(layout)}
              </span>
            </label>
          ))}
          {previewSlide && (
            <>
              <label>
                {t('重排效果预览', 'Reflow preview')}
                <select
                  value={previewSlide.i}
                  disabled={busy}
                  onChange={(e) => setPreviewPage(Number(e.target.value))}
                >
                  {available.map((v) => (
                    <option value={v.i} key={v.i}>
                      {v.i + 1}. {deck.slides[v.i].title}
                    </option>
                  ))}
                </select>
              </label>
              <SlideCanvas
                page={{ ...deck.slides[previewSlide.i], arrangement: previewSlide.layout }}
                index={previewSlide.i}
                total={deck.slides.length}
                context={context}
                theme={theme}
                size={size}
                label={t('重排后的页面', 'Slide after reflow')}
                art={
                  art &&
                  (['cover', 'closing'].includes(deck.slides[previewSlide.i].layout)
                    ? art.cover
                    : deck.slides[previewSlide.i].layout === 'section'
                      ? art.section
                      : art.content)
                }
              />
            </>
          )}
          {available.length > 0 && (
            <button
              type="button"
              className="primary"
              disabled={busy || !chosen.length}
              onClick={() => {
                onApply({
                  ...deck,
                  slides: deck.slides.map((s, i) =>
                    chosen.includes(i) ? { ...s, arrangement: suggestedArrangement(s) } : s,
                  ),
                });
                setReview(undefined);
              }}
            >
              {t(
                '应用所选 ' + chosen.length + ' 页布局',
                chosen.length === 1
                  ? 'Apply the layout to 1 slide'
                  : 'Apply layouts to ' + chosen.length + ' slides',
              )}
            </button>
          )}
        </ToolSheet>
      )}
    </section>
  );
}
