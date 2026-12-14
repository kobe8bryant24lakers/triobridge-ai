import type { Ref } from 'react';
import { ArrowDown, ArrowUp, Plus, RefreshCw, RotateCcw, Sparkles, Trash2 } from '../ui/icons';
import { AutoGrowTextarea } from '../ui/AutoGrowTextarea';
import { t } from '../i18n';
import { englishCount } from './presentation-runtime';
import { LAYOUT_LABELS } from '../presentation/content';
import {
  cleanPlan,
  layoutSupport,
  PLAN_LIMITS,
  planProblems,
  supportedLayouts,
  type DeckPlan,
  type PlanSlide,
} from '../presentation/plan';
import type { MaterialContext, SlideLayout } from '../presentation/types';

interface Props {
  plan: DeckPlan;
  context: MaterialContext;
  busy: boolean;
  outdated: boolean;
  canRestore: boolean;
  onChange: (next: DeckPlan) => void;
  onBuild: () => void;
  onReplan: () => void;
  onRestore: () => void;
  headingRef?: Ref<HTMLHeadingElement>;
  /** Off when a card's header already names the plan and counts its slides. */
  heading?: boolean;
}

/** Edits a slide plan: one card per slide with its takeaway, layout, data and points. */
export function SlidePlan({
  plan,
  context,
  busy,
  outdated,
  canRestore,
  onChange,
  onBuild,
  onReplan,
  onRestore,
  headingRef,
  heading = true,
}: Props) {
  const support = layoutSupport(context);
  const layouts = supportedLayouts(support);
  const problems = planProblems(cleanPlan(plan), context);
  const count = plan.slides.length;
  const tableLabel = (id: string) => {
    const material = context.materials.find((m) => m.tables.some((table) => table.id === id));
    const table = material?.tables.find((entry) => entry.id === id);
    return material && table ? `${material.name} · ${table.name}` : id;
  };
  const setSlides = (slides: PlanSlide[]) => onChange({ ...plan, slides });
  const update = (index: number, patch: Partial<PlanSlide>) =>
    setSlides(plan.slides.map((slide, i) => (i === index ? { ...slide, ...patch } : slide)));
  const focusLater = (id: string, fallback?: string) =>
    requestAnimationFrame(() => {
      const target = document.getElementById(id) as HTMLButtonElement | null;
      const other = fallback ? document.getElementById(fallback) : null;
      (target && !target.disabled ? target : other)?.focus();
    });
  function changeLayout(index: number, layout: SlideLayout) {
    update(index, {
      layout,
      tableId:
        layout === 'chart'
          ? support.chart[0]?.id
          : layout === 'table'
            ? support.table[0]?.id
            : undefined,
      imageId: layout === 'image' ? support.image[0]?.id : undefined,
    });
  }
  function move(index: number, by: -1 | 1) {
    const slides = [...plan.slides];
    const target = index + by;
    [slides[index], slides[target]] = [slides[target], slides[index]];
    setSlides(slides);
    // Keep focus on the moved slide; at the end of the list, use its other move button.
    const [same, other] = by < 0 ? ['up', 'down'] : ['down', 'up'];
    focusLater(`slide-plan-${same}-${target}`, `slide-plan-${other}-${target}`);
  }
  function addAfter(index: number) {
    const slides = [...plan.slides];
    slides.splice(index + 1, 0, { title: '', layout: 'bullets', points: [], sources: [] });
    setSlides(slides);
    focusLater(`slide-plan-title-${index + 1}`);
  }
  return (
    <section className="slide-plan" aria-labelledby={heading ? 'slide-plan-heading' : undefined}>
      {heading && (
        <div className="section-heading">
          <h2 id="slide-plan-heading" ref={headingRef} tabIndex={-1}>
            {t('页面规划', 'Slide plan')}
          </h2>
          <span>{t(`${count} 页`, englishCount(count, 'slide'))}</span>
        </div>
      )}
      <p className="field-help">
        {t(
          '每页写一句要让听众记住的结论，再选版式和要点。生成时会严格按此规划。',
          'Give each slide one takeaway, then choose its layout and points. The deck follows this plan exactly.',
        )}
      </p>
      {outdated && (
        <p className="notice warning" role="status">
          {t(
            '规划后素材或要求有变化。可以重新规划，或检查后按此规划生成。',
            'Sources or the brief changed after planning. Plan again, or review this plan and build from it.',
          )}
        </p>
      )}
      <label className="field-label">
        {t('演示稿标题', 'Presentation title')}
        <input
          value={plan.title}
          disabled={busy}
          onChange={(e) => onChange({ ...plan, title: e.target.value })}
        />
      </label>
      {/* Column names for the rows; each field also carries its slide's full name. */}
      <div className="slide-plan-columns" aria-hidden="true">
        <span />
        <span>{t('结论', 'Takeaway')}</span>
        <span>{t('版式', 'Layout')}</span>
        <span>{t('要点（每行一条）', 'Points (one per line)')}</span>
        <span />
      </div>
      <ol className="slide-plan-rows">
        {plan.slides.map((slide, index) => {
          const n = index + 1;
          const tables =
            slide.layout === 'chart'
              ? support.chart
              : slide.layout === 'table'
                ? support.table
                : undefined;
          // A layout the current sources no longer support stays visible; a blocker explains it.
          const options = layouts.includes(slide.layout) ? layouts : [slide.layout, ...layouts];
          return (
            <li className="slide-plan-row" key={index}>
              <h3 className="slide-plan-row__number">
                <span aria-hidden="true">{n}</span>
                <span className="sr-only">{t(`第 ${n} 页`, `Slide ${n}`)}</span>
              </h3>
              <label className="slide-plan-row__takeaway">
                <span className="slide-plan-row__label">{t('结论', 'Takeaway')}</span>
                <input
                  id={`slide-plan-title-${index}`}
                  aria-label={t(`第 ${n} 页结论`, `Slide ${n} takeaway`)}
                  value={slide.title}
                  disabled={busy}
                  onChange={(e) => update(index, { title: e.target.value })}
                />
              </label>
              <div className="slide-plan-row__layout">
                <label>
                  <span className="slide-plan-row__label">{t('版式', 'Layout')}</span>
                  <select
                    aria-label={t(`第 ${n} 页版式`, `Slide ${n} layout`)}
                    value={slide.layout}
                    disabled={busy}
                    onChange={(e) => changeLayout(index, e.target.value as SlideLayout)}
                  >
                    {options.map((layout) => (
                      <option key={layout} value={layout}>
                        {LAYOUT_LABELS[layout]}
                      </option>
                    ))}
                  </select>
                </label>
                {tables && (
                  <label>
                    <span className="slide-plan-row__label">{t('数据', 'Data')}</span>
                    <select
                      aria-label={t(`第 ${n} 页数据`, `Slide ${n} data`)}
                      value={slide.tableId ?? ''}
                      disabled={busy}
                      onChange={(e) => update(index, { tableId: e.target.value })}
                    >
                      {!tables.some((table) => table.id === slide.tableId) && (
                        <option value="">{t('请选择数据表', 'Choose a table')}</option>
                      )}
                      {tables.map((table) => (
                        <option key={table.id} value={table.id}>
                          {tableLabel(table.id)}
                        </option>
                      ))}
                    </select>
                  </label>
                )}
                {slide.layout === 'image' && (
                  <label>
                    <span className="slide-plan-row__label">{t('图片', 'Image')}</span>
                    <select
                      aria-label={t(`第 ${n} 页图片`, `Slide ${n} image`)}
                      value={slide.imageId ?? ''}
                      disabled={busy}
                      onChange={(e) => update(index, { imageId: e.target.value })}
                    >
                      {!support.image.some((image) => image.id === slide.imageId) && (
                        <option value="">{t('请选择图片', 'Choose an image')}</option>
                      )}
                      {support.image.map((image) => (
                        <option key={image.id} value={image.id}>
                          {image.name}
                        </option>
                      ))}
                    </select>
                  </label>
                )}
              </div>
              <label className="slide-plan-row__points">
                <span className="slide-plan-row__label">
                  {t('要点（每行一条）', 'Points (one per line)')}
                </span>
                <AutoGrowTextarea
                  aria-label={t(`第 ${n} 页要点（每行一条）`, `Slide ${n} points (one per line)`)}
                  minRows={1}
                  maxRows={4}
                  value={slide.points.join('\n')}
                  disabled={busy}
                  onChange={(e) => update(index, { points: e.target.value.split('\n') })}
                />
              </label>
              <div className="slide-plan-actions">
                <button
                  type="button"
                  id={`slide-plan-up-${index}`}
                  className="icon-button"
                  aria-label={t(`第 ${n} 页上移`, `Move slide ${n} up`)}
                  title={t('上移', 'Move up')}
                  disabled={busy || index === 0}
                  onClick={() => move(index, -1)}
                >
                  <ArrowUp size={16} aria-hidden="true" />
                </button>
                <button
                  type="button"
                  id={`slide-plan-down-${index}`}
                  className="icon-button"
                  aria-label={t(`第 ${n} 页下移`, `Move slide ${n} down`)}
                  title={t('下移', 'Move down')}
                  disabled={busy || index === count - 1}
                  onClick={() => move(index, 1)}
                >
                  <ArrowDown size={16} aria-hidden="true" />
                </button>
                <button
                  type="button"
                  className="icon-button"
                  aria-label={t(`在第 ${n} 页后添加一页`, `Add a slide after slide ${n}`)}
                  title={t('在后面添加一页', 'Add a slide after')}
                  disabled={busy || count >= PLAN_LIMITS.maxSlides}
                  onClick={() => addAfter(index)}
                >
                  <Plus size={16} aria-hidden="true" />
                </button>
                <button
                  type="button"
                  className="icon-button"
                  aria-label={t(`删除第 ${n} 页`, `Remove slide ${n}`)}
                  title={t('删除', 'Remove')}
                  disabled={busy || count <= PLAN_LIMITS.minSlides}
                  onClick={() => setSlides(plan.slides.filter((_, i) => i !== index))}
                >
                  <Trash2 size={16} aria-hidden="true" />
                </button>
              </div>
            </li>
          );
        })}
      </ol>
      {problems.length > 0 && (
        <ul id="slide-plan-problems" className="slide-plan-problems">
          {problems.map((problem, i) => (
            <li key={i}>{problem.text}</li>
          ))}
        </ul>
      )}
      <div className="button-row">
        <button
          type="button"
          className="primary"
          disabled={busy || problems.length > 0}
          aria-describedby={problems.length ? 'slide-plan-problems' : undefined}
          onClick={onBuild}
        >
          <Sparkles size={17} aria-hidden="true" />
          {t('按规划生成整套 PPT', 'Build deck from plan')}
        </button>
        <button type="button" className="secondary" disabled={busy} onClick={onReplan}>
          <RefreshCw size={16} aria-hidden="true" />
          {t('重新规划', 'Plan again')}
        </button>
        {canRestore && (
          <button type="button" className="text-button" disabled={busy} onClick={onRestore}>
            <RotateCcw size={15} aria-hidden="true" />
            {t('恢复上一版规划', 'Restore previous plan')}
          </button>
        )}
      </div>
    </section>
  );
}
