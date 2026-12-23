import { useEffect, type ReactNode, type Ref } from 'react';
import { ArrowDown, ArrowUp, ChevronDown, Plus, RefreshCw, RotateCcw, Trash2 } from '../ui/icons';
import { AutoGrowTextarea } from '../ui/AutoGrowTextarea';
import { Button } from '../ui/Button';
import { cx } from '../ui/cx';
import { revealOpened } from '../ui/reveal';
import { t } from '../i18n';
import { DeckTitle } from './DeckTitle';
import { LayoutDrawing } from './LayoutDrawing';
import { englishCount } from './presentation-runtime';
import type { InsertBarProps } from './presentation/InsertBar';
import { figureList, TextDataNote } from './workbench/figure-notes';
import { LAYOUT_LABELS } from '../presentation/content';
import {
  cleanPlan,
  layoutSupport,
  PLAN_LIMITS,
  planProblems,
  supportedLayouts,
  type DeckPlan,
  type PlanLayout,
  type PlanProblem,
  type PlanSlide,
} from '../presentation/plan';
import { strayFigures, textTables } from '../presentation/text-data';
import type { MaterialContext } from '../presentation/types';

const tableLabel = (context: MaterialContext, id: string) => {
  const material = context.materials.find((m) => m.tables.some((table) => table.id === id));
  const table = material?.tables.find((entry) => entry.id === id);
  return material && table ? `${material.name} · ${table.name}` : undefined;
};

/** A slide's second line: its layout, then the data it draws on or how much it holds. */
export function planNote(slide: PlanSlide, context: MaterialContext): string {
  const { layout } = slide;
  const count = slide.points.filter((point) => point.trim()).length;
  const detail =
    layout === 'chart' || layout === 'table'
      ? tableLabel(context, slide.tableId ?? '')
      : layout === 'image'
        ? context.materials.find((material) => material.id === slide.imageId)?.name
        : ['cover', 'section', 'statement', 'closing'].includes(layout) || !count
          ? undefined
          : layout === 'metrics'
            ? t(`${count} 项`, englishCount(count, 'metric'))
            : layout === 'process'
              ? t(`${count} 步`, englishCount(count, 'step'))
              : t(`${count} 条`, englishCount(count, 'point'));
  return [LAYOUT_LABELS[layout], detail].filter(Boolean).join(' · ');
}

const PROBLEM_ID = 'slide-plan-problem';
const fieldId = (field: 'title' | 'points' | 'data', index: number) =>
  `slide-plan-${field}-${index}`;

/** Focuses the first of `ids` that can take it, once the rows have been drawn again. */
function focusLater(...ids: string[]) {
  requestAnimationFrame(() => {
    const found = ids.map((id) => document.getElementById(id) as HTMLButtonElement | null);
    found.find((element) => element && !element.disabled)?.focus();
  });
}

/** Opens the slide a problem is on, at the field that holds it. */
export function revealPlanSlide(problem: PlanProblem, onOpen: (index: number) => void) {
  if (problem.index === undefined) return;
  onOpen(problem.index);
  focusLater(fieldId(problem.field ?? 'title', problem.index));
}

/** A plan's actions: build the deck, plan again, and what keeps the plan from being built. */
export function planBar({
  plan,
  context,
  busy,
  onBuild,
  onReplan,
  onFix,
}: {
  plan: DeckPlan;
  context: MaterialContext;
  busy: boolean;
  onBuild: () => void;
  onReplan: () => void;
  onFix: (problem: PlanProblem) => void;
}): InsertBarProps {
  const count = plan.slides.length;
  const [problem] = planProblems(cleanPlan(plan), context);
  return {
    label: t('使用这份规划', 'Use this plan'),
    primary: {
      label: t(`按规划生成 ${count} 页`, `Build ${englishCount(count, 'slide')}`),
      onClick: onBuild,
      disabled: busy || Boolean(problem),
      describedBy: problem && PROBLEM_ID,
    },
    secondary: {
      label: t('重新规划', 'Plan again'),
      icon: <RefreshCw size={16} />,
      onClick: onReplan,
      disabled: busy,
    },
    children:
      problem &&
      (problem.index === undefined ? (
        <p id={PROBLEM_ID} className="plan-problem">
          {problem.text}
        </p>
      ) : (
        <button
          type="button"
          id={PROBLEM_ID}
          className="text-button plan-problem"
          disabled={busy}
          onClick={() => onFix(problem)}
        >
          {problem.text}
        </button>
      )),
  };
}

interface Props {
  plan: DeckPlan;
  /** The plan's sources: the files, and the tables it took from text. */
  context: MaterialContext;
  /** What the figures of those tables are checked against. */
  text?: string;
  busy: boolean;
  outdated: boolean;
  canRestore: boolean;
  onChange: (next: DeckPlan) => void;
  onRestore: () => void;
  /** The one slide open to its fields, if any. */
  open: number | undefined;
  onOpen: (index: number | undefined) => void;
  headingRef?: Ref<HTMLHeadingElement>;
  /** Off when a card's header already names the plan and counts its slides. */
  heading?: boolean;
  /** Its actions, where no card's footer holds them. */
  children?: ReactNode;
}

/** A slide plan as an outline: a row per slide, each opening to its takeaway, layout and points. */
export function SlidePlan({
  plan,
  context,
  text = '',
  busy,
  outdated,
  canRestore,
  onChange,
  onRestore,
  open,
  onOpen,
  headingRef,
  heading = true,
  children,
}: Props) {
  // An opened row shows its fields above the footer, with the row itself still in view.
  useEffect(() => {
    if (open !== undefined)
      revealOpened(document.getElementById(`slide-plan-row-${open}`)?.closest('li') ?? null);
  }, [open]);
  const support = layoutSupport(context);
  const layouts = supportedLayouts(support);
  /** A slide's table when it came from text, and its figures that the text doesn't have. */
  const fromText = (slide: PlanSlide) => {
    const table =
      ['chart', 'table'].includes(slide.layout) &&
      textTables(context).find(({ id }) => id === slide.tableId);
    return table ? { table, stray: strayFigures(table, text) } : undefined;
  };
  const problems = planProblems(cleanPlan(plan), context);
  const count = plan.slides.length;
  const setSlides = (slides: PlanSlide[]) => onChange({ ...plan, slides });
  const update = (index: number, patch: Partial<PlanSlide>) =>
    setSlides(plan.slides.map((slide, i) => (i === index ? { ...slide, ...patch } : slide)));
  function changeLayout(index: number, layout: PlanLayout) {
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
    // The slide stays open and keeps the focus; at the end of the list, on its other button.
    onOpen(target);
    const [same, other] = by < 0 ? ['up', 'down'] : ['down', 'up'];
    focusLater(`slide-plan-${same}-${target}`, `slide-plan-${other}-${target}`);
  }
  function addAfter(index: number) {
    const slides = [...plan.slides];
    slides.splice(index + 1, 0, { title: '', layout: 'bullets', points: [], sources: [] });
    setSlides(slides);
    onOpen(index + 1);
    focusLater(fieldId('title', index + 1));
  }
  function remove(index: number) {
    setSlides(plan.slides.filter((_, i) => i !== index));
    onOpen(undefined);
    // The row that takes its place, or the last one.
    focusLater(`slide-plan-row-${Math.min(index, count - 2)}`);
  }

  function fields(slide: PlanSlide, index: number) {
    const n = index + 1;
    const written = fromText(slide);
    const tables =
      slide.layout === 'chart'
        ? support.chart
        : slide.layout === 'table'
          ? support.table
          : undefined;
    // A layout the current sources no longer support stays visible; the row says what's wrong.
    const options = layouts.includes(slide.layout) ? layouts : [slide.layout, ...layouts];
    return (
      <div id={`slide-plan-fields-${index}`} className="slide-plan-row__fields">
        <label>
          {t('结论', 'Takeaway')}
          <input
            id={fieldId('title', index)}
            aria-label={t(`第 ${n} 页结论`, `Slide ${n} takeaway`)}
            value={slide.title}
            disabled={busy}
            onChange={(e) => update(index, { title: e.target.value })}
          />
        </label>
        <label>
          {t('版式', 'Layout')}
          <select
            aria-label={t(`第 ${n} 页版式`, `Slide ${n} layout`)}
            value={slide.layout}
            disabled={busy}
            onChange={(e) => changeLayout(index, e.target.value as PlanLayout)}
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
            {t('数据', 'Data')}
            <select
              id={fieldId('data', index)}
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
                  {tableLabel(context, table.id) ?? table.id}
                </option>
              ))}
            </select>
          </label>
        )}
        {written && (
          <div className="slide-plan-data">
            <div className="table-scroll">
              <table>
                <thead>
                  <tr>
                    {written.table.headers.map((header, i) => (
                      <th key={i}>{header}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {written.table.rows.map((row, i) => (
                    <tr key={i}>
                      {row.map((cell, j) => (
                        <td key={j}>{String(cell ?? '')}</td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <TextDataNote {...written} />
          </div>
        )}
        {slide.layout === 'image' && (
          <label>
            {t('图片', 'Image')}
            <select
              id={fieldId('data', index)}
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
        <label>
          {t('要点（每行一条）', 'Points (one per line)')}
          <AutoGrowTextarea
            id={fieldId('points', index)}
            aria-label={t(`第 ${n} 页要点（每行一条）`, `Slide ${n} points (one per line)`)}
            minRows={2}
            maxRows={6}
            value={slide.points.join('\n')}
            disabled={busy}
            onChange={(e) => update(index, { points: e.target.value.split('\n') })}
          />
        </label>
        <div className="slide-plan-actions">
          <Button
            id={`slide-plan-up-${index}`}
            variant="subtle"
            size="compact"
            icon={<ArrowUp size={16} />}
            aria-label={t(`第 ${n} 页上移`, `Move slide ${n} up`)}
            title={t('上移', 'Move up')}
            disabled={busy || index === 0}
            onClick={() => move(index, -1)}
          >
            {t('上移', 'Up')}
          </Button>
          <Button
            id={`slide-plan-down-${index}`}
            variant="subtle"
            size="compact"
            icon={<ArrowDown size={16} />}
            aria-label={t(`第 ${n} 页下移`, `Move slide ${n} down`)}
            title={t('下移', 'Move down')}
            disabled={busy || index === count - 1}
            onClick={() => move(index, 1)}
          >
            {t('下移', 'Down')}
          </Button>
          <Button
            variant="subtle"
            size="compact"
            icon={<Plus size={16} />}
            aria-label={t(`在第 ${n} 页后添加一页`, `Add a slide after slide ${n}`)}
            title={t('在后面添加一页', 'Add a slide after')}
            disabled={busy || count >= PLAN_LIMITS.maxSlides}
            onClick={() => addAfter(index)}
          >
            {t('加一页', 'Add')}
          </Button>
          <Button
            variant="subtle"
            size="compact"
            className="slide-plan-actions__remove"
            icon={<Trash2 size={16} />}
            aria-label={t(`删除第 ${n} 页`, `Remove slide ${n}`)}
            title={t('删除', 'Remove')}
            disabled={busy || count <= PLAN_LIMITS.minSlides}
            onClick={() => remove(index)}
          >
            {t('删除', 'Remove')}
          </Button>
        </div>
      </div>
    );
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
      <DeckTitle
        label={t('演示稿标题', 'Presentation title')}
        value={plan.title}
        disabled={busy}
        onChange={(title) => onChange({ ...plan, title })}
      />
      <p className="field-help">
        {t(
          '点开一页可以修改。生成时严格按此规划。',
          'Open a slide to edit it. The deck follows the plan.',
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
      <ol className="slide-plan-rows">
        {plan.slides.map((slide, index) => {
          const n = index + 1;
          const isOpen = index === open;
          const problem = problems.find((item) => item.index === index);
          const stray = problem ? [] : (fromText(slide)?.stray ?? []);
          return (
            <li className="slide-plan-row" key={index}>
              <h3>
                <button
                  type="button"
                  id={`slide-plan-row-${index}`}
                  className="slide-plan-row__toggle"
                  aria-expanded={isOpen}
                  aria-controls={isOpen ? `slide-plan-fields-${index}` : undefined}
                  title={slide.title || undefined}
                  onClick={() => onOpen(isOpen ? undefined : index)}
                >
                  <span className="slide-plan-row__number" aria-hidden="true">
                    {n}
                  </span>
                  <span className="sr-only">{t(`第 ${n} 页`, `Slide ${n}`)}</span>{' '}
                  <LayoutDrawing layout={slide.layout} />
                  <span className="slide-plan-row__text">
                    <span className="slide-plan-row__title">
                      {slide.title.trim() ? slide.title : t('未填写结论', 'No takeaway yet')}
                    </span>{' '}
                    <span
                      className={cx(
                        'slide-plan-row__note',
                        problem && 'slide-plan-row__note--problem',
                        stray.length > 0 && 'slide-plan-row__note--check',
                      )}
                    >
                      {problem
                        ? problem.text
                        : stray.length
                          ? t(
                              `请核对：${figureList(stray)} 没有在原文中找到`,
                              `Check ${figureList(stray)}: not in the text`,
                            )
                          : planNote(slide, context)}
                    </span>
                  </span>
                  <ChevronDown size={16} />
                </button>
              </h3>
              {isOpen && fields(slide, index)}
            </li>
          );
        })}
      </ol>
      {canRestore && (
        <button type="button" className="text-button" disabled={busy} onClick={onRestore}>
          <RotateCcw size={16} />
          {t('恢复上一版规划', 'Restore previous plan')}
        </button>
      )}
      {children}
    </section>
  );
}
