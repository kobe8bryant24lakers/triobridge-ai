import type { ReactNode } from 'react';
import { t } from '../../i18n';
import { Button } from '../../ui/Button';
import { LoaderCircle, ScanText } from '../../ui/icons';

export interface SourceRowProps {
  /** What was read, or the next step when nothing was. */
  summary: ReactNode;
  /** A formula's target line, in place of a selection. */
  target?: { label: string; value: string };
  readLabel: string;
  reading: boolean;
  readDisabled: boolean;
  onRead: () => void;
  /** Whether the source text is shown; with no source it always is. */
  expanded: boolean;
  canCollapse: boolean;
  onToggle: () => void;
  /** Shown under the row whether or not the text is, such as a read warning. */
  notes?: ReactNode;
  /** The labelled source textarea and its counters. */
  children: ReactNode;
}

/** One line for what the work starts from, with Read and the source text behind a toggle. */
export function SourceRow({
  summary,
  target,
  readLabel,
  reading,
  readDisabled,
  onRead,
  expanded,
  canCollapse,
  onToggle,
  notes,
  children,
}: SourceRowProps) {
  return (
    <div className="source-row">
      <div className="source-row__bar">
        <div className="source-row__summary">
          {target && (
            <p className="source-row__target">
              <span>{target.label}</span>
              <span>{target.value}</span>
            </p>
          )}
          <p className="source-row__text">{summary}</p>
        </div>
        <div className="source-row__actions">
          <Button
            variant="subtle"
            size="compact"
            icon={reading ? <LoaderCircle size={16} className="spin" /> : <ScanText size={16} />}
            onClick={onRead}
            disabled={readDisabled}
          >
            {readLabel}
          </Button>
          {canCollapse && (
            <Button
              variant="subtle"
              size="compact"
              aria-expanded={expanded}
              aria-controls="source-panel"
              onClick={onToggle}
            >
              {expanded ? t('收起原文', 'Hide text') : t('显示原文', 'Show text')}
            </Button>
          )}
        </div>
      </div>
      {notes}
      <div id="source-panel" className="source-row__panel" hidden={!expanded}>
        {children}
      </div>
    </div>
  );
}
