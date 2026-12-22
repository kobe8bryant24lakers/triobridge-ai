import type { ReactNode, Ref } from 'react';
import { t } from '../../i18n';
import { cx } from '../../ui/cx';
import { FailureNote, type FailureNoteProps } from './FailureNote';
import { Waiting, type WaitingInfo } from './Waiting';

export interface ResultPanelProps {
  panelRef: Ref<HTMLElement>;
  /** Names the region; 结果预览 by default. */
  label?: string;
  hasResult: boolean;
  /** The kind of result: 草稿, 回答, 公式, 报告, 新工作表 or 大纲. */
  title: string;
  /** What the result holds, such as 4 处修改 or 2 节 · 1 张表. */
  count?: string;
  status?: { text: string; tone: 'done' | 'warning' };
  provenance?: string;
  /** A request under way. Before there is a result, the card is the wait and nothing else;
      with one, or an outline, the footer waits. */
  waiting?: WaitingInfo;
  /** Why there is no result, in the same way. */
  failure?: FailureNoteProps;
  /** Edit, Done and friends, in the header. */
  editControls?: ReactNode;
  /** The view switch and other header additions. */
  headerExtra?: ReactNode;
  /** A line under the header, such as why the changes can't be marked. */
  note?: ReactNode;
  /** Shown in place of a result before one exists, such as a report outline. */
  placeholder?: ReactNode;
  /** Figure checks and warnings, under the result. */
  checks: ReactNode[];
  /** Tools, actions and refine, after the checks. */
  after?: ReactNode;
  children?: ReactNode;
}

/** The result: its kind and size, its content and checks; or why there is none yet. */
export function ResultPanel({
  panelRef,
  label,
  hasResult,
  title,
  count,
  status,
  provenance,
  waiting,
  failure,
  editControls,
  headerExtra,
  note,
  placeholder,
  checks,
  after,
  children,
}: ResultPanelProps) {
  return (
    <section
      ref={panelRef}
      tabIndex={-1}
      className={cx('result-area', hasResult && 'has-result')}
      aria-label={label ?? t('结果预览', 'Result preview')}
      aria-busy={Boolean(waiting)}
    >
      {hasResult && (
        <div className="result-header">
          <h2 id="result-heading">{title}</h2>
          {/* Once written, that is what matters, and it takes the size's place on the row. */}
          {count && status?.tone !== 'done' && <span className="result-count">{count}</span>}
          {status && (
            <span className={cx('result-status', `result-status--${status.tone}`)}>
              {status.text}
            </span>
          )}
          <span className="result-header__spacer" />
          {headerExtra}
          {editControls}
        </div>
      )}
      {hasResult && note}
      {!hasResult &&
        (placeholder ??
          (waiting ? <Waiting {...waiting} lines /> : failure && <FailureNote {...failure} />))}
      {hasResult && children}
      {hasResult && checks.length > 0 && <div className="result-checks">{checks}</div>}
      {hasResult && provenance && <p className="result-model">{provenance}</p>}
      {hasResult && after}
    </section>
  );
}
