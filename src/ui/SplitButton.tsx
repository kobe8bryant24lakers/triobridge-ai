import type { MouseEvent, ReactNode, Ref } from 'react';
import { Button } from './Button';
import { cx } from './cx';
import { ChevronDown } from './icons';
import { MenuButton, type MenuEntry } from './MenuButton';

export interface SplitButtonProps {
  label: string;
  /** The brand fill for a write; a quiet outline where the main action changes nothing. */
  variant?: 'primary' | 'secondary';
  icon?: ReactNode;
  onClick: (event: MouseEvent<HTMLButtonElement>) => void;
  disabled?: boolean;
  /** The id of what describes the main action, such as why it can't be used. */
  describedBy?: string;
  /** Names the menu toggle, such as 更多写入方式. */
  menuLabel: string;
  entries: MenuEntry[];
  menuDisabled?: boolean;
  /** Exposes the toggle, so a dialog opened from the menu can return focus to it. */
  toggleRef?: Ref<HTMLButtonElement>;
}

/** The main action, with the alternatives behind a chevron. Without alternatives, a button. */
export function SplitButton({
  label,
  variant = 'primary',
  icon,
  onClick,
  disabled,
  describedBy,
  menuLabel,
  entries,
  menuDisabled,
  toggleRef,
}: SplitButtonProps) {
  const split = entries.length > 0;
  return (
    <div
      className={cx(
        'ui-split-button',
        `ui-split-button--${variant}`,
        split && 'ui-split-button--split',
      )}
    >
      <Button
        variant={variant}
        icon={icon}
        onClick={onClick}
        disabled={disabled}
        title={label}
        aria-describedby={describedBy}
        className="ui-split-button__main"
      >
        <span>{label}</span>
      </Button>
      {split && (
        <MenuButton
          className="ui-split-button__menu"
          // With nothing to write, the arrow steps back with the main action it sits beside.
          variant={disabled ? 'secondary' : variant}
          label={<ChevronDown size={16} />}
          accessibleLabel={menuLabel}
          title={menuLabel}
          entries={entries}
          align="end"
          disabled={menuDisabled}
          triggerRef={toggleRef}
        />
      )}
    </div>
  );
}
