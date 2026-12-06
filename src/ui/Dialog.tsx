import {
  useEffect,
  useId,
  useRef,
  type KeyboardEvent,
  type ReactNode,
  type RefObject,
} from 'react';
import { cx } from './cx';

export interface DialogProps {
  title: string;
  children: ReactNode;
  /** The buttons, right-aligned. */
  footer: ReactNode;
  busy?: boolean;
  onCancel: () => void;
  initialFocus?: RefObject<HTMLElement | null>;
  /** Where focus goes when the dialog closes; otherwise what had focus when it opened. */
  returnFocus?: HTMLElement | null;
  className?: string;
}

const FOCUSABLE =
  'button:not(:disabled), [tabindex="0"], input[type="radio"]:checked:not(:disabled)';

/**
 * A modal Office-style dialog named by its title. Tab cycles inside it in every
 * Office WebView (Safari's default keyboard policy otherwise skips buttons), and
 * Escape cancels unless the dialog is busy.
 */
export function Dialog({
  title,
  children,
  footer,
  busy = false,
  onCancel,
  initialFocus,
  returnFocus,
  className,
}: DialogProps) {
  const dialog = useRef<HTMLDialogElement>(null);
  const titleId = useId();

  useEffect(() => {
    const previous = returnFocus || (document.activeElement as HTMLElement | null);
    const element = dialog.current;
    if (element && !element.open) element.showModal?.();
    (initialFocus?.current ?? element?.querySelector<HTMLElement>(FOCUSABLE))?.focus();
    return () => {
      element?.close?.();
      requestAnimationFrame(() => {
        if (!element?.open && previous?.isConnected) previous.focus();
      });
    };
  }, []);

  function onKeyDown(event: KeyboardEvent<HTMLDialogElement>) {
    if (event.key === 'Escape') {
      event.preventDefault();
      if (!busy) onCancel();
      return;
    }
    if (event.key !== 'Tab') return;
    const targets = Array.from(event.currentTarget.querySelectorAll<HTMLElement>(FOCUSABLE));
    if (!targets.length) return;
    event.preventDefault();
    const index = targets.indexOf(document.activeElement as HTMLElement);
    const next = event.shiftKey
      ? index <= 0
        ? targets.length - 1
        : index - 1
      : (index + 1) % targets.length;
    targets[next].focus();
  }

  return (
    <dialog
      ref={dialog}
      className={cx('ui-dialog', className)}
      aria-labelledby={titleId}
      onKeyDown={onKeyDown}
      onCancel={(event) => {
        // Escape is handled above; other close requests land here.
        event.preventDefault();
        if (!busy) onCancel();
      }}
    >
      <h2 id={titleId} className="ui-dialog__title">
        {title}
      </h2>
      <div className="ui-dialog__body">{children}</div>
      <div className="ui-dialog__footer">{footer}</div>
    </dialog>
  );
}
