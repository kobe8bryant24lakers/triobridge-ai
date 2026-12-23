import { useState } from 'react';
import { ListChecks } from '../ui/icons';
import { ToolSheet } from './presentation/ToolSheet';
import { t } from '../i18n';
import { WIDE } from '../presentation/render';
import { titleFit } from '../presentation/slide-scene';
import type { DeckContent, DeckSlide } from '../presentation/types';
import { figureList } from './workbench/figure-notes';

/**
 * `stray` gives the figures of a slide's data that the text they came from doesn't have. Slides
 * made again are `sourced`: from the slides they were.
 */
export function deckFindings(
  deck: DeckContent,
  stray?: (slide: DeckSlide) => string[],
  sourced = false,
) {
  const seen = new Set<string>();
  return deck.slides.flatMap((slide, index) => {
    const reasons: string[] = [];
    // Agenda and section slides name parts of the deck; they make no claim to source.
    if (
      !sourced &&
      !slide.sources.length &&
      slide.layout !== 'agenda' &&
      slide.layout !== 'section'
    )
      reasons.push(t('补上依据或核实来源', 'Check the source for this claim'));
    // Titles get two lines; only one that would still need shrinking at 24 pt is flagged.
    if (titleFit(slide.title, 0.89 * WIDE.width).overflow)
      reasons.push(
        t(
          '标题超过两行，可提炼成一句结论',
          'The title runs past two lines; condense it into one claim',
        ),
      );
    const normalized = slide.title.trim().toLocaleLowerCase();
    if (seen.has(normalized))
      reasons.push(
        t('与前页标题重复，明确这页的作用', 'Differentiate this slide from the earlier one'),
      );
    seen.add(normalized);
    const toCheck = stray?.(slide) ?? [];
    if (toCheck.length)
      reasons.push(
        t(
          `核对 ${figureList(toCheck)}：没有在原文中找到`,
          `Check ${figureList(toCheck)}: not in the text`,
        ),
      );
    if (slide.chart && !slide.chart.unit)
      reasons.push(t('确认图表是否需要标明单位', 'Check the chart unit'));
    const bullets = [...(slide.bullets || []), ...(slide.columns || []).flatMap((c) => c.bullets)];
    if (bullets.some((b) => b.length > 55))
      reasons.push(t('要点较长，可精简或重排', 'Tighten or reflow the longer bullets'));
    if (!slide.notes.trim()) reasons.push(t('补充演讲备注', 'Add speaker notes'));
    return reasons.length ? [{ index, title: slide.title, reasons }] : [];
  });
}
export function DeckReview({
  deck,
  stray,
  sourced,
  busy,
  onSelect,
}: {
  deck: DeckContent;
  stray?: (slide: DeckSlide) => string[];
  sourced?: boolean;
  busy: boolean;
  onSelect: (n: number) => void;
}) {
  const [open, setOpen] = useState(false),
    items = deckFindings(deck, stray, sourced);
  return (
    <div className="deck-review">
      <button
        type="button"
        className="secondary"
        disabled={busy}
        aria-expanded={open}
        onClick={() => setOpen(!open)}
      >
        <ListChecks size={16} />
        {t('检查', 'Review')}
      </button>
      {open && (
        <ToolSheet aria-live="polite">
          {items.length ? (
            <>
              <p className="field-help">
                {t(
                  '点页标题查看原页，再决定如何调整。',
                  'Select a title to inspect the slide and decide what to change.',
                )}
              </p>
              <ol className="deck-findings">
                {items.map((v) => (
                  <li key={v.index}>
                    <button
                      className="text-button"
                      disabled={busy}
                      onClick={() => {
                        onSelect(v.index);
                        setOpen(false);
                      }}
                    >
                      {v.index + 1}. {v.title}
                    </button>
                    <div className="field-help">{v.reasons.join(' · ')}</div>
                  </li>
                ))}
              </ol>
            </>
          ) : (
            <p className="field-help">
              {t(
                '标题、来源、图表单位和备注检查完成，未检出上述问题。',
                'Checked titles, sources, chart units and notes. No issues found in these checks.',
              )}
            </p>
          )}
        </ToolSheet>
      )}
    </div>
  );
}
