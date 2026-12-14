import type { ReactNode, Ref } from 'react';
import { t } from '../../../i18n';
import { Button } from '../../../ui/Button';
import { cx } from '../../../ui/cx';
import { MessageBar } from '../../../ui/MessageBar';
import type { CardKind } from './actions';

/** The cards' titles in both languages, so a finished run's summary follows the language. */
const TITLES: [string, string][] = [
  ['页面规划', 'Slide plan'],
  ['演示稿', 'Deck'],
  ['幻灯片修改', 'Slide changes'],
  ['图表', 'Chart'],
];

/** A card's title until its component reports one: a deck starts as its plan. */
export function startTitle(kind: CardKind): string {
  if (kind === 'deck') return t('页面规划', 'Slide plan');
  if (kind === 'slides') return t('幻灯片修改', 'Slide changes');
  return t('图表', 'Chart');
}

/** A card's title as shown now, for a finished run's summary. */
export function cardTitle(title: string): () => string {
  const pair = TITLES.find((names) => names.includes(title));
  return pair ? () => t(pair[0], pair[1]) : () => title;
}

export interface PptCardProps {
  panelRef: Ref<HTMLElement>;
  /** What the card holds, such as 页面规划 or 演示稿. */
  title: string;
  /** Its size, such as 10 页. */
  count?: string;
  status?: { text: string; tone: 'done' | 'warning' };
  /** Shown while a run is going: 正在规划页面… and the model. */
  generating?: string;
  /** A failed or stopped run; 重试 when it can run again. */
  error?: { text: string; stopped: boolean; onRetry?: () => void; retryDisabled: boolean };
  /** What the last run did. */
  notice?: string;
  onDismissNotice: () => void;
  headerExtra?: ReactNode;
  onDiscard: () => void;
  discardDisabled: boolean;
  children: ReactNode;
}

/**
 * A PowerPoint card in the thread: its header, running and failed states and notice match a
 * text result's, around a deck, slide change or chart component.
 */
export function PptCard({
  panelRef,
  title,
  count,
  status,
  generating,
  error,
  notice,
  onDismissNotice,
  headerExtra,
  onDiscard,
  discardDisabled,
  children,
}: PptCardProps) {
  return (
    <section
      ref={panelRef}
      tabIndex={-1}
      className="result-area has-result ppt-card"
      aria-label={title}
      aria-busy={Boolean(generating)}
    >
      <div className="result-header">
        <h2>{title}</h2>
        {count && <span className="result-count">{count}</span>}
        {status && (
          <span className={cx('result-status', `result-status--${status.tone}`)}>
            {status.text}
          </span>
        )}
        <span className="result-header__spacer" />
        {headerExtra}
      </div>
      {generating && (
        <p className="result-generating" role="status">
          {generating}
        </p>
      )}
      {error && (
        <MessageBar intent={error.stopped ? 'info' : 'error'} className="result-error">
          <span>{error.text}</span>{' '}
          {error.onRetry && (
            <Button
              variant="secondary"
              size="compact"
              onClick={error.onRetry}
              disabled={error.retryDisabled}
            >
              {t('重试', 'Try again')}
            </Button>
          )}
        </MessageBar>
      )}
      {children}
      <div className="ppt-card-footer">
        {notice && (
          <MessageBar intent="success" onDismiss={onDismissNotice}>
            {notice}
          </MessageBar>
        )}
        <Button
          variant="subtle"
          className="action-footer__discard"
          onClick={onDiscard}
          disabled={discardDisabled}
        >
          {t('放弃草稿', 'Discard')}
        </Button>
      </div>
    </section>
  );
}
