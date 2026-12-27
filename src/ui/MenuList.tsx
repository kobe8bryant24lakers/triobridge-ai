import {
  useEffect,
  useId,
  useLayoutEffect,
  useRef,
  type CSSProperties,
  type FocusEvent,
  type KeyboardEvent,
  type ReactNode,
  type RefObject,
} from 'react';
import { cx } from './cx';
import { Check } from './icons';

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
      /** A note under its label. */
      description?: string;
      disabled?: boolean;
      onSelect: () => void;
    }
  | {
      /** A setting turned on or off, with a note under its label. */
      kind: 'checkbox';
      id: string;
      label: string;
      checked: boolean;
      description?: string;
      disabled?: boolean;
      onSelect: () => void;
    }
  | { kind: 'separator'; id: string };

export interface MenuListProps {
  entries: MenuEntry[];
  /** Names the menu; or name it by an element with `labelledBy`. */
  label?: string;
  labelledBy?: string;
  id?: string;
  initialFocus: 'checked' | 'first' | 'last';
  /** Close the menu; `returnFocus` asks the owner to focus what opened it. */
  onClose: (returnFocus: boolean) => void;
  /** Elements that count as inside the menu, such as its trigger. */
  containers?: RefObject<HTMLElement | null>[];
  className?: string;
  style?: CSSProperties;
}

const VIEWPORT_MARGIN = 8;
/** The space between a menu and what opened it, as `.ui-menu` sets below it. */
const MENU_GAP = 4;

/**
 * An open menu following the ARIA menu pattern: arrows wrap, Home and End jump,
 * Enter or Space chooses, Escape and choosing close it and return focus, and Tab,
 * a blur or a pointer down outside close it.
 */
export function MenuList({
  entries,
  label,
  labelledBy,
  id,
  initialFocus,
  onClose,
  containers = [],
  className,
  style,
}: MenuListProps) {
  const menu = useRef<HTMLDivElement>(null);
  const uid = useId();
  const hasChecks = entries.some((entry) => entry.kind === 'radio' || entry.kind === 'checkbox');
  const inside = (node: Node | null) =>
    Boolean(node) &&
    (Boolean(menu.current?.contains(node)) ||
      containers.some((container) => container.current?.contains(node)));

  const items = () =>
    [...(menu.current?.querySelectorAll<HTMLElement>('[data-menu-entry]') ?? [])].filter(
      (item) => item.getAttribute('aria-disabled') !== 'true',
    );

  // Keep the menu inside the viewport: shifted sideways, and above what opened it (the
  // first container) when there is more room there. Then focus the starting item, so
  // focusing never scrolls the page toward where the menu was before it moved.
  useLayoutEffect(() => {
    if (!menu.current) return;
    const box = menu.current.getBoundingClientRect();
    const width = document.documentElement.clientWidth || window.innerWidth;
    const height = document.documentElement.clientHeight || window.innerHeight;
    let shiftX = 0;
    if (box.right > width - VIEWPORT_MARGIN) shiftX = width - VIEWPORT_MARGIN - box.right;
    if (box.left + shiftX < VIEWPORT_MARGIN) shiftX = VIEWPORT_MARGIN - box.left;
    let shiftY = 0;
    const anchor = containers[0]?.current?.getBoundingClientRect();
    if (anchor && box.bottom > height - VIEWPORT_MARGIN) {
      const below = height - VIEWPORT_MARGIN - anchor.bottom;
      const above = anchor.top - VIEWPORT_MARGIN;
      if (above > below) shiftY = anchor.top - MENU_GAP - box.bottom;
    }
    menu.current.style.transform =
      shiftX || shiftY ? `translate(${Math.round(shiftX)}px, ${Math.round(shiftY)}px)` : '';
    const all = items();
    const start =
      initialFocus === 'last'
        ? all[all.length - 1]
        : initialFocus === 'checked'
          ? // The current choice is a checked radio; a checked setting is not a choice.
            (all.find(
              (item) =>
                item.getAttribute('role') === 'menuitemradio' &&
                item.getAttribute('aria-checked') === 'true',
            ) ?? all[0])
          : all[0];
    start?.focus();
  }, []);

  // A pointer down anywhere else closes the menu.
  useEffect(() => {
    const onPointerDown = (event: PointerEvent) => {
      if (!inside(event.target as Node)) onClose(false);
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    return () => document.removeEventListener('pointerdown', onPointerDown, true);
  });

  function choose(entry: Exclude<MenuEntry, { kind: 'separator' }>) {
    if (entry.disabled) return;
    onClose(true);
    entry.onSelect();
  }

  function onKeyDown(event: KeyboardEvent<HTMLDivElement>) {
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
        const chosen = (document.activeElement as HTMLElement | null)?.dataset.menuEntry;
        const entry = entries.find((candidate) => candidate.id === chosen);
        if (entry && entry.kind !== 'separator') choose(entry);
        break;
      }
      case 'Escape':
        event.preventDefault();
        event.stopPropagation();
        onClose(true);
        break;
      case 'Tab':
        onClose(false);
        break;
    }
  }

  function onBlur(event: FocusEvent<HTMLDivElement>) {
    const next = event.relatedTarget as Node | null;
    if (next && !inside(next)) onClose(false);
  }

  return (
    <div
      ref={menu}
      id={id}
      role="menu"
      aria-label={label}
      aria-labelledby={label ? undefined : labelledBy}
      className={cx('ui-menu', className)}
      style={style}
      onKeyDown={onKeyDown}
      onBlur={onBlur}
    >
      {entries.map((entry) =>
        entry.kind === 'separator' ? (
          <div key={entry.id} role="separator" className="ui-menu__separator" />
        ) : (
          <div
            key={entry.id}
            role={
              entry.kind === 'radio'
                ? 'menuitemradio'
                : entry.kind === 'checkbox'
                  ? 'menuitemcheckbox'
                  : 'menuitem'
            }
            aria-checked={entry.kind === 'item' ? undefined : entry.checked}
            aria-disabled={entry.disabled || undefined}
            aria-label={entry.kind === 'item' ? entry.accessibleLabel : undefined}
            // A note describes the choice; it is not part of its name.
            aria-labelledby={
              entry.kind !== 'item' && (entry.kind === 'checkbox' || entry.description)
                ? `${uid}-${entry.id}-label`
                : undefined
            }
            aria-describedby={
              entry.kind !== 'item' && entry.description
                ? `${uid}-${entry.id}-description`
                : undefined
            }
            tabIndex={-1}
            data-menu-entry={entry.id}
            className="ui-menu__item"
            onClick={() => choose(entry)}
          >
            {hasChecks && (
              <span className="ui-menu__check" aria-hidden="true">
                {entry.kind !== 'item' && entry.checked && <Check size={16} />}
              </span>
            )}
            {entry.kind === 'item' && entry.icon}
            {entry.kind !== 'item' && (entry.kind === 'checkbox' || entry.description) ? (
              <span className="ui-menu__label">
                <span id={`${uid}-${entry.id}-label`}>{entry.label}</span>
                {entry.description && (
                  <span id={`${uid}-${entry.id}-description`} className="ui-menu__description">
                    {entry.description}
                  </span>
                )}
              </span>
            ) : (
              <span
                className="ui-menu__label"
                lang={entry.kind === 'item' ? entry.lang : undefined}
              >
                {entry.label}
              </span>
            )}
          </div>
        ),
      )}
    </div>
  );
}
