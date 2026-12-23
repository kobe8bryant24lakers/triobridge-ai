import type { Ref } from 'react';
import { ArrowDown, ArrowUp, Plus, RefreshCw, RotateCcw, Sparkles, Trash2 } from '../ui/icons';
import { t } from '../i18n';
import { ActionFooter, type ActionFooterProps } from './workbench/ActionFooter';
import {
  cleanReportPlan,
  REPORT_PLAN_LIMITS,
  reportPlanProblems,
  type ReportPlanProblem,
  reportTableName,
  reportTables,
  type ReportPlan as Plan,
  type ReportPlanSection,
} from '../core/report-plan';
import type { MaterialContext } from '../presentation/types';

interface Props {
  plan: Plan;
  context: MaterialContext;
  busy: boolean;
  outdated: boolean;
  canRestore: boolean;
  onChange: (next: Plan) => void;
  onBuild: () => void;
  onReplan: () => void;
  onRestore: () => void;
  headingRef?: Ref<HTMLHeadingElement>;
  /** On a card of its own: the rest of that card's footer. Folded under a report, the outline
      ends in a plain row of buttons. */
  footer?: Pick<ActionFooterProps, 'waiting' | 'failure' | 'onDiscard' | 'discardDisabled'>;
}

const PROBLEMS_ID = 'report-plan-problems';
const fieldId = (field: NonNullable<ReportPlanProblem['field']>, index?: number) =>
  ['report-plan', field, index].filter((part) => part !== undefined).join('-');

/** Edits a report outline: one card per section with its heading, points, files and table. */
export function ReportPlan({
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
  footer,
}: Props) {
  const problems = reportPlanProblems(cleanReportPlan(plan, context), context);
  const tables = reportTables(context);
  const count = plan.sections.length;
  const setSections = (sections: ReportPlanSection[]) => onChange({ ...plan, sections });
  const update = (index: number, patch: Partial<ReportPlanSection>) =>
    setSections(
      plan.sections.map((section, i) => (i === index ? { ...section, ...patch } : section)),
    );
  const focusLater = (id: string, fallback?: string) =>
    requestAnimationFrame(() => {
      const target = document.getElementById(id) as HTMLButtonElement | null;
      const other = fallback ? document.getElementById(fallback) : null;
      (target && !target.disabled ? target : other)?.focus();
    });
  function move(index: number, by: -1 | 1) {
    const sections = [...plan.sections];
    const target = index + by;
    [sections[index], sections[target]] = [sections[target], sections[index]];
    setSections(sections);
    // Keep focus on the moved section; at the end of the list, use its other move button.
    const [same, other] = by < 0 ? ['up', 'down'] : ['down', 'up'];
    focusLater(`report-plan-${same}-${target}`, `report-plan-${other}-${target}`);
  }
  function addAfter(index: number) {
    const sections = [...plan.sections];
    sections.splice(index + 1, 0, { heading: '', points: [], sources: [] });
    setSections(sections);
    focusLater(fieldId('heading', index + 1));
  }
  const build = {
    label: t('按提纲生成报告', 'Build report'),
    disabled: busy || problems.length > 0,
    describedBy: problems.length ? PROBLEMS_ID : undefined,
    onClick: onBuild,
  };
  const again = { label: t('重新列提纲', 'Outline again'), disabled: busy, onClick: onReplan };
  const restore = canRestore && (
    <button type="button" className="text-button" disabled={busy} onClick={onRestore}>
      <RotateCcw size={15} aria-hidden="true" />
      {t('恢复上一版提纲', 'Restore previous outline')}
    </button>
  );
  const outline = (
    <section className="report-plan" aria-labelledby="report-plan-heading">
      <div className="section-heading">
        <h2 id="report-plan-heading" ref={headingRef} tabIndex={-1}>
          {t('报告提纲', 'Report outline')}
        </h2>
        <span>{t(`${count} 节`, count === 1 ? '1 section' : `${count} sections`)}</span>
      </div>
      <p className="field-help">
        {t(
          '确认每节写什么、依据哪些文件，再按提纲生成。报告会沿用这里的节数、顺序和标题。',
          'Settle what each section covers and which files it uses, then build. The report keeps these sections, their order and headings.',
        )}
      </p>
      {outdated && (
        <p className="notice warning" role="status">
          {t(
            '提纲生成后，要求、参考内容或文件有变化。可以重新列提纲，或检查后按此提纲生成。',
            'The requirements, source text or files changed after outlining. Outline again, or review this outline and build from it.',
          )}
        </p>
      )}
      <label className="field-label">
        {t('报告标题', 'Report title')}
        <input
          id={fieldId('title')}
          value={plan.title}
          disabled={busy}
          onChange={(e) => onChange({ ...plan, title: e.target.value })}
        />
      </label>
      <ol className="report-plan-list">
        {plan.sections.map((section, index) => {
          const n = index + 1;
          const missingTable = section.tableId && !tables.some((x) => x.id === section.tableId);
          return (
            <li className="report-plan-card" key={index}>
              <div className="report-plan-card-head">
                <h3>{t(`第 ${n} 节`, `Section ${n}`)}</h3>
                <div className="report-plan-actions">
                  <button
                    type="button"
                    id={`report-plan-up-${index}`}
                    className="icon-button"
                    aria-label={t(`第 ${n} 节上移`, `Move section ${n} up`)}
                    title={t('上移', 'Move up')}
                    disabled={busy || index === 0}
                    onClick={() => move(index, -1)}
                  >
                    <ArrowUp size={16} aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    id={`report-plan-down-${index}`}
                    className="icon-button"
                    aria-label={t(`第 ${n} 节下移`, `Move section ${n} down`)}
                    title={t('下移', 'Move down')}
                    disabled={busy || index === count - 1}
                    onClick={() => move(index, 1)}
                  >
                    <ArrowDown size={16} aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    className="icon-button"
                    aria-label={t(`在第 ${n} 节后添加一节`, `Add a section after section ${n}`)}
                    title={t('在后面添加一节', 'Add a section after')}
                    disabled={busy || count >= REPORT_PLAN_LIMITS.maxSections}
                    onClick={() => addAfter(index)}
                  >
                    <Plus size={16} aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    className="icon-button"
                    aria-label={t(`删除第 ${n} 节`, `Remove section ${n}`)}
                    title={t('删除', 'Remove')}
                    disabled={busy || count <= REPORT_PLAN_LIMITS.minSections}
                    onClick={() => setSections(plan.sections.filter((_, i) => i !== index))}
                  >
                    <Trash2 size={16} aria-hidden="true" />
                  </button>
                </div>
              </div>
              {/* The card heading names the section; each control's full name includes it too. */}
              <label>
                {t('标题', 'Heading')}
                <input
                  id={fieldId('heading', index)}
                  aria-label={t(`第 ${n} 节标题`, `Section ${n} heading`)}
                  value={section.heading}
                  disabled={busy}
                  onChange={(e) => update(index, { heading: e.target.value })}
                />
              </label>
              <label>
                {t('要点（每行一条）', 'Points (one per line)')}
                <textarea
                  id={fieldId('points', index)}
                  aria-label={t(`第 ${n} 节要点（每行一条）`, `Section ${n} points (one per line)`)}
                  rows={2}
                  value={section.points.join('\n')}
                  disabled={busy}
                  onChange={(e) => update(index, { points: e.target.value.split('\n') })}
                />
              </label>
              {context.materials.length > 0 && (
                <fieldset className="report-plan-files" disabled={busy}>
                  <legend>{t(`第 ${n} 节依据的文件`, `Files for section ${n}`)}</legend>
                  {context.materials.map((material) => (
                    <label key={material.id}>
                      <input
                        type="checkbox"
                        checked={section.sources.includes(material.id)}
                        onChange={(e) =>
                          update(index, {
                            sources: e.target.checked
                              ? [...section.sources, material.id]
                              : section.sources.filter((id) => id !== material.id),
                          })
                        }
                      />
                      {material.name}
                    </label>
                  ))}
                </fieldset>
              )}
              {(tables.length > 0 || section.tableId) && (
                <label>
                  {t('表格', 'Table')}
                  <select
                    id={fieldId('table', index)}
                    aria-label={t(`第 ${n} 节表格`, `Section ${n} table`)}
                    value={section.tableId ?? ''}
                    disabled={busy}
                    onChange={(e) => update(index, { tableId: e.target.value || undefined })}
                  >
                    <option value="">{t('不使用表格', 'No table')}</option>
                    {missingTable && (
                      <option value={section.tableId} disabled>
                        {t('表格已不可用', 'Table no longer available')}
                      </option>
                    )}
                    {tables.map((table) => (
                      <option key={table.id} value={table.id}>
                        {reportTableName(context, table)}
                      </option>
                    ))}
                  </select>
                </label>
              )}
            </li>
          );
        })}
      </ol>
      {footer ? (
        restore
      ) : (
        <>
          {problems.length > 0 && (
            <ul id={PROBLEMS_ID} className="report-plan-problems">
              {problems.map(({ text }, i) => (
                <li key={i}>{text}</li>
              ))}
            </ul>
          )}
          <div className="button-row">
            <button
              type="button"
              className="primary"
              disabled={build.disabled}
              aria-describedby={build.describedBy}
              onClick={build.onClick}
            >
              <Sparkles size={17} aria-hidden="true" />
              {build.label}
            </button>
            <button
              type="button"
              className="secondary"
              disabled={again.disabled}
              onClick={again.onClick}
            >
              <RefreshCw size={16} aria-hidden="true" />
              {again.label}
            </button>
            {restore}
          </div>
        </>
      )}
    </section>
  );
  if (!footer) return outline;
  // The footer stays over the request box, so it names one thing at a time, as a slide plan's
  // does, and leads to it.
  const [problem] = problems;
  return (
    <>
      {outline}
      <ActionFooter
        label={t('报告提纲', 'Report outline')}
        primary={build}
        secondary={{ ...again, icon: <RefreshCw size={16} /> }}
        {...footer}
      >
        {problem &&
          (problem.field ? (
            <button
              type="button"
              id={PROBLEMS_ID}
              className="text-button plan-problem"
              disabled={busy}
              onClick={() => focusLater(fieldId(problem.field!, problem.index))}
            >
              {problem.text}
            </button>
          ) : (
            <p id={PROBLEMS_ID} className="plan-problem">
              {problem.text}
            </p>
          ))}
      </ActionFooter>
    </>
  );
}
