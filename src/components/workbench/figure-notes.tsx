import type { ReactNode } from 'react';
import { figuresIn, type FigureCheck } from '../../core/figures';
import { t } from '../../i18n';
import type { MaterialTable } from '../../presentation/types';
import { cx } from '../../ui/cx';
import { AlertCircle, CheckCheck, Info } from '../../ui/icons';

// The first eight figures; Chinese then gives the total (等 N 个), English what's left.
export const figureList = (figures: string[]) =>
  figures.slice(0, 8).join(t('、', ', ')) +
  (figures.length > 8 ? t(` 等 ${figures.length} 个`, ` and ${figures.length - 8} more`) : '');

/**
 * What the local figure check found, one line each: every figure kept (for tasks that must keep
 * them), figures missing from the draft, and figures the source doesn't have.
 */
export function figureNotes(check: FigureCheck | undefined, keep: boolean): ReactNode[] {
  if (!check) return [];
  return [
    keep && check.sourceCount > 0 && !check.missing.length && (
      <p key="kept" className="result-check" role="status">
        <CheckCheck size={16} />
        {t(
          `原文中的 ${check.sourceCount} 个数字都已保留`,
          `All ${check.sourceCount} ${check.sourceCount === 1 ? 'figure' : 'figures'} kept`,
        )}
      </p>
    ),
    check.missing.length > 0 && (
      <p key="missing" className="result-check" role="status">
        <Info size={16} />
        {t(
          `草稿缺少：${figureList(check.missing)}`,
          `Missing from the draft: ${figureList(check.missing)}`,
        )}
      </p>
    ),
    check.added.length > 0 && (
      <p key="added" className="result-check" role="status">
        <Info size={16} />
        {t(
          `原文中没有：${figureList(check.added)}`,
          `Not in your source: ${figureList(check.added)}`,
        )}
      </p>
    ),
  ].filter(Boolean);
}

/**
 * Whether the figures of a table taken from text are in that text: that they all are, or the
 * ones to look at. `origin` names the text where the page around it doesn't.
 */
export function TextDataNote({
  table,
  stray,
  origin,
}: {
  table: MaterialTable;
  stray: string[];
  origin?: string;
}) {
  const count = table.rows
    .flatMap((row) => row.slice(1))
    .reduce<number>((sum, cell) => sum + figuresIn(String(cell ?? ''), true).length, 0);
  const all = count === 1 ? 'Its one figure is' : `All ${count} figures are`;
  const note = stray.length
    ? t(
        `请核对：${figureList(stray)} 没有在原文中找到，可能经过换算或合计。`,
        `Check ${figureList(stray)}: not in the text. It may have been converted or added up.`,
      )
    : origin
      ? count
        ? t(
            `数据从${origin}中整理，${count} 个数字都能在原文中找到。`,
            `Taken from ${origin}. ${all} in the text.`,
          )
        : t(`内容从${origin}中整理。`, `Taken from ${origin}.`)
      : count > 0 && t(`${count} 个数字都能在原文中找到。`, `${all} in the text.`);
  if (!note) return null;
  return (
    <p className={cx('result-check', stray.length > 0 && 'result-check--warning')} role="status">
      {stray.length ? <AlertCircle size={16} /> : <CheckCheck size={16} />}
      {note}
    </p>
  );
}
