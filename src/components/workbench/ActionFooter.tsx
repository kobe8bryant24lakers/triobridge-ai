import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type MouseEvent,
  type ReactNode,
  type Ref,
} from 'react';
import { t } from '../../i18n';
import { Button, IconButton } from '../../ui/Button';
import { focusIsLost } from '../../ui/focus';
import { CheckCheck, Copy, MoreHorizontal } from '../../ui/icons';
import { MenuButton, type MenuEntry } from '../../ui/MenuButton';
import { SplitButton } from '../../ui/SplitButton';
import { useKeepFocusClear } from '../../ui/useKeepFocusClear';
import { Waiting, type WaitingInfo } from './Waiting';

/** What a write did, and how to undo it. */
export interface Written {
  text: string;
  undo: string;
}

export interface ActionFooterProps {
  /** Names the actions, such as 使用这份草稿; 写入 unless given. */
  label?: string;
  /** The main action: the write this result is for, or 复制 when it can't be written. */
  primary?: {
    label: string;
    icon?: ReactNode;
    onClick: (event: MouseEvent<HTMLButtonElement>) => void;
    disabled: boolean;
    /** Copying changes nothing, so as a main action it leaves the brand colour to writes. */
    quiet?: boolean;
    /** The id of what says why it can't be used. */
    describedBy?: string;
  };
  /** One more action beside it, such as 重新规划. */
  secondary?: { label: string; icon?: ReactNode; onClick: () => void; disabled: boolean };
  /** Copy beside a main write; absent when Copy is the main action. */
  copy?: { onCopy: () => void; disabled: boolean };
  /** The other ways to use the result, behind the split button's chevron. */
  alternatives?: MenuEntry[];
  /** Names the chevron; 更多写入方式 unless given. */
  menuLabel?: string;
  toggleRef?: Ref<HTMLButtonElement>;
  onDiscard: () => void;
  discardDisabled: boolean;
  /** Short lines on what a write does and what gets sent, one per line. */
  notes?: ReactNode[];
  /** What was written, in place of the main action and 放弃. The other ways to use the result
      that still work go behind ⋯. */
  written?: Written;
  /** What is under way: after a moment it takes the place of the buttons and notes. */
  waiting?: WaitingInfo;
  /** Why the last request on the card failed, or that it was stopped: a FailureNote. */
  failure?: ReactNode;
  /** A message about the last action, such as 结果已复制。 */
  notice?: ReactNode;
  /** Above the buttons: a confirmation, or what keeps the main action from running. */
  children?: ReactNode;
}

/** A step shorter than this never shows a wait: the buttons only rest. */
const SHOW_WAIT_AFTER = 250;

/**
 * Whether the wait has taken the buttons' place, and where the focus goes meanwhile. The
 * button pressed rests, then goes: the keyboard stays in the footer, and gets the button back
 * when the step was too quick to show.
 */
function useWait(footer: { readonly current: HTMLElement | null }, waiting: boolean) {
  const [shown, setShown] = useState(false);
  const pressed = useRef<HTMLElement>(undefined);
  // Before the browser drops the focus of a button that has just been disabled.
  useLayoutEffect(() => {
    const active = document.activeElement;
    if (waiting) {
      pressed.current =
        active instanceof HTMLElement && footer.current?.contains(active) ? active : undefined;
      return;
    }
    const button = pressed.current as (HTMLElement & { disabled?: boolean }) | undefined;
    pressed.current = undefined;
    if (button && focusIsLost())
      (button.isConnected && !button.disabled ? button : footer.current)?.focus({
        preventScroll: true,
      });
  }, [waiting]);
  useEffect(() => {
    if (!waiting) {
      setShown(false);
      return;
    }
    const timer = setTimeout(() => setShown(true), SHOW_WAIT_AFTER);
    return () => clearTimeout(timer);
  }, [waiting]);
  useLayoutEffect(() => {
    if (shown && pressed.current && focusIsLost()) footer.current?.focus({ preventScroll: true });
  }, [shown]);
  return waiting && shown;
}

/**
 * The end of a card in the thread: one split button, one more action at most, and 放弃. It
 * stays above the request box while the card scrolls (assistant.css), so it keeps what gets
 * focus in the card clear of itself.
 */
export function ActionFooter({
  label,
  primary,
  secondary,
  copy,
  alternatives = [],
  menuLabel,
  toggleRef,
  onDiscard,
  discardDisabled,
  notes = [],
  written,
  waiting,
  failure,
  notice,
  children,
}: ActionFooterProps) {
  const footer = useRef<HTMLDivElement>(null);
  useKeepFocusClear(footer);
  const waits = useWait(footer, Boolean(waiting));
  return (
    <div
      ref={footer}
      tabIndex={-1}
      className="action-footer"
      role="group"
      aria-label={label ?? t('写入', 'Write')}
    >
      {failure}
      {notice}
      {children}
      {waits && waiting ? (
        <Waiting {...waiting} />
      ) : (
        <>
          <div className="action-footer__row">
            {written && (
              <p role="status" className="written">
                <CheckCheck size={16} />
                <span>
                  <strong className="written__text">{written.text}</strong>{' '}
                  <span className="written__undo">{written.undo}</span>
                </span>
              </p>
            )}
            {!written && primary && (
              <SplitButton
                label={primary.label}
                variant={primary.quiet ? 'secondary' : 'primary'}
                icon={primary.icon}
                onClick={primary.onClick}
                disabled={primary.disabled}
                describedBy={primary.describedBy}
                menuLabel={menuLabel ?? t('更多写入方式', 'More ways to write')}
                entries={alternatives}
                toggleRef={toggleRef}
              />
            )}
            {copy && (
              <IconButton
                label={t('复制', 'Copy')}
                icon={<Copy size={16} />}
                onClick={copy.onCopy}
                disabled={copy.disabled}
              />
            )}
            {secondary && (
              <Button
                variant="subtle"
                className="action-footer__secondary"
                icon={secondary.icon}
                onClick={secondary.onClick}
                disabled={secondary.disabled}
              >
                {secondary.label}
              </Button>
            )}
            {written && alternatives.length > 0 && (
              <MenuButton
                className="action-footer__more"
                label={null}
                icon={<MoreHorizontal size={16} />}
                accessibleLabel={t('更多操作', 'More actions')}
                title={t('更多操作', 'More actions')}
                align="end"
                entries={alternatives}
              />
            )}
            {!written && (
              <Button
                variant="subtle"
                className="action-footer__discard"
                onClick={onDiscard}
                disabled={discardDisabled}
              >
                {t('放弃', 'Discard')}
              </Button>
            )}
          </div>
          {!written &&
            notes.map((note, index) => (
              <p key={index} className="action-footer__note">
                {note}
              </p>
            ))}
        </>
      )}
    </div>
  );
}
