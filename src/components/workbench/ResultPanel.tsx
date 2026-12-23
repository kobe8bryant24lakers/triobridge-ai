import type { ReactNode, Ref } from 'react';
import { t } from '../../i18n';
import { Button } from '../../ui/Button';
import { cx } from '../../ui/cx';
import { MessageBar } from '../../ui/MessageBar';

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
  /** Shown while generating: 正在生成… and the model. */
  generating?: string;
  /** A failed or stopped generation, with 重试. */
  error?: { text: string; stopped: boolean; onRetry: () => void; retryDisabled: boolean };
  emptyText: string;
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

/** The result: its kind and size, the generating and failure states, the content and its checks. */
export function ResultPanel({
  panelRef,
  label,
  hasResult,
  title,
  count,
  status,
  provenance,
  generating,
  error,
  emptyText,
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
      aria-busy={Boolean(generating)}
    >
      <div className="result-header">
        <h2 id="result-heading">{hasResult ? title : t('结果', 'Result')}</h2>
        {/* Once written, that is what matters, and it takes the size's place on the row. */}
        {hasResult && count && status?.tone !== 'done' && (
          <span className="result-count">{count}</span>
        )}
        {hasResult && status && (
          <span className={cx('result-status', `result-status--${status.tone}`)}>
            {status.text}
          </span>
        )}
        <span className="result-header__spacer" />
        {hasResult && headerExtra}
        {hasResult && editControls}
      </div>
      {hasResult && note}
      {generating && (
        <p className="result-generating" role="status">
          {generating}
        </p>
      )}
      {error && (
        <MessageBar intent={error.stopped ? 'info' : 'error'} className="result-error">
          <span>{error.text}</span>{' '}
          <Button
            variant="secondary"
            size="compact"
            onClick={error.onRetry}
            disabled={error.retryDisabled}
          >
            {t('重试', 'Try again')}
          </Button>
        </MessageBar>
      )}
      {!hasResult && placeholder}
      {!hasResult && !placeholder && !generating && !error && (
        <p className="result-empty">{emptyText}</p>
      )}
      {hasResult && children}
      {hasResult && checks.length > 0 && <div className="result-checks">{checks}</div>}
      {hasResult && provenance && <p className="result-model">{provenance}</p>}
      {hasResult && after}
    </section>
  );
}
