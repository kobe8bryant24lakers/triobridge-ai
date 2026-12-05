import {
  useEffect,
  useId,
  useLayoutEffect,
  useRef,
  useState,
  type FocusEvent,
  type KeyboardEvent,
  type ReactNode,
} from 'react';
import { cx } from './cx';
import { Check, ChevronDown } from './icons';

export type MenuEntry =
  | {
      kind: 'item';
      id: string;
      label: string;
      accessibleLabel?: string;
      lang?: string;
      icon?: ReactNode;
      disabled?: boolean;
      onSelect: () => void;
    }
  | {
      kind: 'radio';
      id: string;
      label: string;
      checked: boolean;
      disabled?: boolean;
      onSelect: () => void;
    }
  | { kind: 'separator'; id: string };

export interface MenuButtonProps {
  label: ReactNode;
  accessibleLabel?: string;
  title?: string;
  icon?: ReactNode;
  chevron?: boolean;
  entries: MenuEntry[];
  disabled?: boolean;
  variant?: 'subtle' | 'secondary';
  size?: 'default' | 'compact';
  align?: 'start' | 'end';
  menuLabel?: string;
  className?: string;
}

const VIEWPORT_MARGIN = 8;

/**
 * A button that opens a menu, following the ARIA menu-button pattern:
 * Enter, Space and ArrowDown open on the checked (or first) item, ArrowUp on the last;
 * arrows wrap, Home and End jump; Enter or Space chooses; Escape and choosing return focus.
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
}: MenuButtonProps) {
  const [open, setOpen] = useState(false);
  const openAt = useRef<'checked' | 'last'>('checked');
  const triggerId = useId();
  const menuId = useId();
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const menu = useRef<HTMLDivElement>(null);
  const hasRadios = entries.some((entry) => entry.kind === 'radio');

  const items = () =>
    [...(menu.current?.querySelectorAll<HTMLElement>('[data-menu-entry]') ?? [])].filter(
      (item) => item.getAttribute('aria-disabled') !== 'true',
    );

  function show(at: 'checked' | 'last') {
    openAt.current = at;
    setOpen(true);
  }
  function close(returnFocus: boolean) {
    setOpen(false);
    if (returnFocus) trigger.current?.focus({ preventScroll: true });
  }

  // Focus the starting item, then keep the menu inside the viewport.
  useLayoutEffect(() => {
    if (!open || !menu.current) return;
    const all = items();
    const start =
      openAt.current === 'last'
        ? all[all.length - 1]
        : (all.find((item) => item.getAttribute('aria-checked') === 'true') ?? all[0]);
    start?.focus();
    const box = menu.current.getBoundingClientRect();
    const width = document.documentElement.clientWidth || window.innerWidth;
    let shift = 0;
    if (box.right > width - VIEWPORT_MARGIN) shift = width - VIEWPORT_MARGIN - box.right;
    if (box.left + shift < VIEWPORT_MARGIN) shift = VIEWPORT_MARGIN - box.left;
    menu.current.style.transform = shift ? `translateX(${Math.round(shift)}px)` : '';
  }, [open]);

  // A pointer down anywhere else closes the menu.
  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as Node)) setOpen(false);
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    return () => document.removeEventListener('pointerdown', onPointerDown, true);
  }, [open]);

  useEffect(() => {
    if (disabled) setOpen(false);
  }, [disabled]);

  function choose(entry: Exclude<MenuEntry, { kind: 'separator' }>) {
    if (entry.disabled) return;
    close(true);
    entry.onSelect();
  }

  function onTriggerKeyDown(event: KeyboardEvent<HTMLButtonElement>) {
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      show(event.key === 'ArrowUp' ? 'last' : 'checked');
    }
  }

  function onMenuKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const all = items();
    const index = all.indexOf(document.activeElement as HTMLElement);
    const focus = (next: number) => all[(next + all.length) % all.length]?.focus();
    switch (event.key) {
      case 'ArrowDown':
        event.preventDefault();
        focus(index + 1);
        break;
      case 'ArrowUp':
        event.preventDefault();
        focus(index < 0 ? -1 : index - 1);
        break;
      case 'Home':
        event.preventDefault();
        focus(0);
        break;
      case 'End':
        event.preventDefault();
        focus(-1);
        break;
      case 'Enter':
      case ' ': {
        event.preventDefault();
        const id = (document.activeElement as HTMLElement | null)?.dataset.menuEntry;
        const entry = entries.find((candidate) => candidate.id === id);
        if (entry && entry.kind !== 'separator') choose(entry);
        break;
      }
      case 'Escape':
        event.preventDefault();
        event.stopPropagation();
        close(true);
        break;
      case 'Tab':
        setOpen(false);
        break;
    }
  }

  function onMenuBlur(event: FocusEvent<HTMLDivElement>) {
    const next = event.relatedTarget as Node | null;
    if (next && !root.current?.contains(next)) setOpen(false);
  }

  return (
    <div ref={root} className={cx('ui-menu-button', className)}>
      <button
        ref={trigger}
        id={triggerId}
        type="button"
        className={cx(
          'ui-button',
          `ui-button--${variant}`,
          `ui-button--${size}`,
          'ui-menu-button__trigger',
        )}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? menuId : undefined}
        aria-label={accessibleLabel}
        title={title}
        disabled={disabled}
        onClick={() => (open ? close(false) : show('checked'))}
        onKeyDown={onTriggerKeyDown}
      >
        {icon}
        {label !== undefined && label !== null && label !== '' && (
          <span className="ui-menu-button__label">{label}</span>
        )}
        {chevron && <ChevronDown size={16} className="ui-menu-button__chevron" />}
      </button>
      {open && (
        <div
          ref={menu}
          id={menuId}
          role="menu"
          aria-label={menuLabel ?? accessibleLabel}
          aria-labelledby={(menuLabel ?? accessibleLabel) ? undefined : triggerId}
          className={cx('ui-menu', align === 'end' && 'ui-menu--end')}
          onKeyDown={onMenuKeyDown}
          onBlur={onMenuBlur}
        >
          {entries.map((entry) =>
            entry.kind === 'separator' ? (
              <div key={entry.id} role="separator" className="ui-menu__separator" />
            ) : (
              <div
                key={entry.id}
                role={entry.kind === 'radio' ? 'menuitemradio' : 'menuitem'}
                aria-checked={entry.kind === 'radio' ? entry.checked : undefined}
                aria-disabled={entry.disabled || undefined}
                aria-label={entry.kind === 'item' ? entry.accessibleLabel : undefined}
                tabIndex={-1}
                data-menu-entry={entry.id}
                className="ui-menu__item"
                onClick={() => choose(entry)}
              >
                {hasRadios && (
                  <span className="ui-menu__check" aria-hidden="true">
                    {entry.kind === 'radio' && entry.checked && <Check size={16} />}
                  </span>
                )}
                {entry.kind === 'item' && entry.icon}
                <span
                  className="ui-menu__label"
                  lang={entry.kind === 'item' ? entry.lang : undefined}
                >
                  {entry.label}
                </span>
              </div>
            ),
          )}
        </div>
      )}
    </div>
  );
}
