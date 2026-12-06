import { useEffect, useId, useRef, type MouseEvent, type ReactNode, type RefObject } from 'react';
import { Button } from '../../ui/Button';
import type { MenuEntry } from '../../ui/MenuButton';
import { SplitButton } from '../../ui/SplitButton';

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

/** The element `element` scrolls with: its nearest scrolling ancestor, or the page. */
function scrollerOf(element: Element): Element {
  for (let node = element.parentElement; node; node = node.parentElement) {
    const { overflowY } = getComputedStyle(node);
    if ((overflowY === 'auto' || overflowY === 'scroll') && node.scrollHeight > node.clientHeight)
      return node;
  }
  return document.scrollingElement ?? document.documentElement;
}

/**
 * Keeps a focused field in the result clear of the pinned bar. A browser won't scroll to a
 * field it already counts as visible, even when the bar covers it, so once its own focus
 * scrolling is done, the field is moved up by what the bar covers. What scrolls is the
 * container the bar sticks to, not one the field sits in, such as the filmstrip.
 */
function useKeepFocusClear(bar: RefObject<HTMLDivElement | null>) {
  useEffect(() => {
    const result = bar.current?.parentElement;
    if (!result) return;
    function keepClear(event: FocusEvent) {
      const field = event.target;
      if (!(field instanceof Element) || bar.current?.contains(field)) return;
      requestAnimationFrame(() => {
        if (!bar.current || document.activeElement !== field) return;
        const covered =
          field.getBoundingClientRect().bottom - bar.current.getBoundingClientRect().top;
        if (covered > 0) scrollerOf(bar.current).scrollBy?.({ top: covered + 8 });
      });
    }
    result.addEventListener('focusin', keepClear);
    return () => result.removeEventListener('focusin', keepClear);
  }, [bar]);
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
