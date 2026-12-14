import { useId, useRef, type MouseEvent, type ReactNode, type RefObject } from 'react';
import { Button } from '../../ui/Button';
import type { MenuEntry } from '../../ui/MenuButton';
import { SplitButton } from '../../ui/SplitButton';
import { useKeepFocusClear } from '../../ui/useKeepFocusClear';

export interface InsertBarProps {
  /** Names the bar, such as 使用这份草稿. */
  label: string;
  /** Where the main action puts the result. */
  note?: ReactNode;
  download?: { label: string; icon: ReactNode; onClick: () => void; disabled: boolean };
  primary?: {
    label: string;
    icon?: ReactNode;
    onClick: (event: MouseEvent<HTMLButtonElement>) => void;
    disabled: boolean;
  };
  /** The other ways to use the result, behind the split button's chevron. Without them,
      the main action is a plain button. */
  alternatives?: MenuEntry[];
  menuLabel?: string;
  toggleRef?: RefObject<HTMLButtonElement | null>;
  /** A confirmation shown above the actions. */
  children?: ReactNode;
}

/** The pinned bar that ends a PowerPoint result: a note, Download and the main action. */
export function InsertBar({
  label,
  note,
  download,
  primary,
  alternatives = [],
  menuLabel = '',
  toggleRef,
  children,
}: InsertBarProps) {
  const headingId = useId();
  const bar = useRef<HTMLDivElement>(null);
  useKeepFocusClear(bar);
  return (
    <div ref={bar} className="ppt-insert-bar" role="group" aria-labelledby={headingId}>
      <h3 id={headingId} className="sr-only">
        {label}
      </h3>
      {children}
      <div className="ppt-insert-bar__row">
        {note && <p className="ppt-insert-bar__note">{note}</p>}
        <div className="ppt-insert-bar__actions">
          {download && (
            <Button
              variant={primary ? 'secondary' : 'primary'}
              icon={download.icon}
              onClick={download.onClick}
              disabled={download.disabled}
            >
              {download.label}
            </Button>
          )}
          {primary && (
            <SplitButton
              label={primary.label}
              icon={primary.icon}
              onClick={primary.onClick}
              disabled={primary.disabled}
              menuLabel={menuLabel}
              entries={alternatives}
              toggleRef={toggleRef}
            />
          )}
        </div>
      </div>
    </div>
  );
}
