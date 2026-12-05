import {
  useEffect,
  useId,
  useRef,
  useState,
  type KeyboardEvent,
  type ReactNode,
  type Ref,
} from 'react';
import { cx } from './cx';
import { ChevronDown } from './icons';
import { MenuList, type MenuEntry } from './MenuList';

export type { MenuEntry } from './MenuList';

export interface MenuButtonProps {
  label: ReactNode;
  accessibleLabel?: string;
  title?: string;
  icon?: ReactNode;
  chevron?: boolean;
  entries: MenuEntry[];
  disabled?: boolean;
  variant?: 'subtle' | 'secondary' | 'primary';
  size?: 'default' | 'compact';
  align?: 'start' | 'end';
  menuLabel?: string;
  className?: string;
  /** Exposes the trigger, for example to return focus to it after a dialog. */
  triggerRef?: Ref<HTMLButtonElement>;
}

function assignRef<T>(ref: Ref<T> | undefined, value: T | null) {
  if (typeof ref === 'function') ref(value);
  else if (ref) (ref as { current: T | null }).current = value;
}

/**
 * A button that opens a menu, following the ARIA menu-button pattern:
 * Enter, Space and ArrowDown open on the checked (or first) item, ArrowUp on the last;
 * choosing an item or Escape returns focus to the button.
 */
export function MenuButton({
  label,
  accessibleLabel,
  title,
  icon,
  chevron,
  entries,
  disabled,
  variant = 'subtle',
  size = 'default',
  align = 'start',
  menuLabel,
  className,
  triggerRef,
}: MenuButtonProps) {
  const [open, setOpen] = useState<false | 'checked' | 'last'>(false);
  const triggerId = useId();
  const menuId = useId();
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement | null>(null);

  function close(returnFocus: boolean) {
    setOpen(false);
    if (returnFocus) trigger.current?.focus({ preventScroll: true });
  }

  useEffect(() => {
    if (disabled) setOpen(false);
  }, [disabled]);

  function onTriggerKeyDown(event: KeyboardEvent<HTMLButtonElement>) {
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      setOpen(event.key === 'ArrowUp' ? 'last' : 'checked');
    }
  }

  return (
    <div ref={root} className={cx('ui-menu-button', className)}>
      <button
        ref={(element) => {
          trigger.current = element;
          assignRef(triggerRef, element);
        }}
        id={triggerId}
        type="button"
        className={cx(
          'ui-button',
          `ui-button--${variant}`,
          `ui-button--${size}`,
          'ui-menu-button__trigger',
        )}
        aria-haspopup="menu"
        aria-expanded={Boolean(open)}
        aria-controls={open ? menuId : undefined}
        aria-label={accessibleLabel}
        title={title}
        disabled={disabled}
        onClick={() => (open ? close(false) : setOpen('checked'))}
        onKeyDown={onTriggerKeyDown}
      >
        {icon}
        {label !== undefined && label !== null && label !== '' && (
          <span className="ui-menu-button__label">{label}</span>
        )}
        {chevron && <ChevronDown size={16} className="ui-menu-button__chevron" />}
      </button>
      {open && (
        <MenuList
          id={menuId}
          entries={entries}
          label={menuLabel ?? accessibleLabel}
          labelledBy={triggerId}
          initialFocus={open}
          onClose={close}
          containers={[root]}
          className={align === 'end' ? 'ui-menu--end' : undefined}
        />
      )}
    </div>
  );
}
