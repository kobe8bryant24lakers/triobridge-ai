import { useId, useRef, type MouseEvent, type ReactNode, type RefObject } from 'react';
import { Button } from '../../ui/Button';
import type { MenuEntry } from '../../ui/MenuButton';
import { SplitButton } from '../../ui/SplitButton';
import { useKeepFocusClear } from '../../ui/useKeepFocusClear';

export interface InsertBarProps {
  /** Names the bar, such as 使用这份草稿. */
  label: string;
  /** What a card's write did, such as 已在末尾插入 8 页: its footer says so in place of the
      main action. A page says it in a notice and keeps its bar. */
  written?: string;
  /** Where the main action puts the result. */
  note?: ReactNode;
  /** One more action beside the main one, such as 下载完整 PPT. */
  secondary?: { label: string; icon?: ReactNode; onClick: () => void; disabled: boolean };
  primary?: {
    label: string;
    icon?: ReactNode;
    onClick: (event: MouseEvent<HTMLButtonElement>) => void;
    disabled: boolean;
    /** The id of what says why it can't be used. */
    describedBy?: string;
  };
  /** The other ways to use the result, behind the split button's chevron. Without them,
      the main action is a plain button. */
  alternatives?: MenuEntry[];
  menuLabel?: string;
  toggleRef?: RefObject<HTMLButtonElement | null>;
  /** Above the actions: a confirmation, or what keeps the main one from running. */
  children?: ReactNode;
}

/** The pinned bar that ends a PowerPoint result on a page: a note and its actions. */
export function InsertBar({
  label,
  note,
  secondary,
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
          {secondary && (
            <Button
              variant={primary ? 'secondary' : 'primary'}
              icon={secondary.icon}
              onClick={secondary.onClick}
              disabled={secondary.disabled}
            >
              {secondary.label}
            </Button>
          )}
          {primary && (
            <SplitButton
              label={primary.label}
              icon={primary.icon}
              onClick={primary.onClick}
              disabled={primary.disabled}
              describedBy={primary.describedBy}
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
