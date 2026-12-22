import type { ReactNode } from 'react';
import type { FigureCheck } from '../../core/figures';
import { t } from '../../i18n';
import { CheckCheck, Info } from '../../ui/icons';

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
