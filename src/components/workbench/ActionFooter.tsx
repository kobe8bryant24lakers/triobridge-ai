import { useRef, type MouseEvent, type ReactNode, type Ref } from 'react';
import { t } from '../../i18n';
import { Button, IconButton } from '../../ui/Button';
import { Copy } from '../../ui/icons';
import type { MenuEntry } from '../../ui/MenuButton';
import { SplitButton } from '../../ui/SplitButton';
import { useKeepFocusClear } from '../../ui/useKeepFocusClear';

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
  /** Why the last request on the card failed, or that it was stopped: a FailureNote. */
  failure?: ReactNode;
  /** A message about the last action, such as 结果已复制。 */
  notice?: ReactNode;
  /** Above the buttons: a confirmation, or what keeps the main action from running. */
  children?: ReactNode;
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
  failure,
  notice,
  children,
}: ActionFooterProps) {
  const footer = useRef<HTMLDivElement>(null);
  useKeepFocusClear(footer);
  return (
    <div
      ref={footer}
      className="action-footer"
      role="group"
      aria-label={label ?? t('写入', 'Write')}
    >
      {failure}
      {notice}
      {children}
      <div className="action-footer__row">
        {primary && (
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
        <Button
          variant="subtle"
          className="action-footer__discard"
          onClick={onDiscard}
          disabled={discardDisabled}
        >
          {t('放弃', 'Discard')}
        </Button>
      </div>
      {notes.map((note, index) => (
        <p key={index} className="action-footer__note">
          {note}
        </p>
      ))}
    </div>
  );
}
