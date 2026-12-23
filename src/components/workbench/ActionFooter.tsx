import type { MouseEvent, ReactNode, RefObject } from 'react';
import { t } from '../../i18n';
import { Button, IconButton } from '../../ui/Button';
import { Copy } from '../../ui/icons';
import type { MenuEntry } from '../../ui/MenuButton';
import { SplitButton } from '../../ui/SplitButton';

export interface ActionFooterProps {
  /** The main action: the write this result is for, or 复制 when it can't be written. */
  primary?: {
    label: string;
    icon: ReactNode;
    onClick: (event: MouseEvent<HTMLButtonElement>) => void;
    disabled: boolean;
    /** Copying changes nothing, so as a main action it leaves the brand colour to writes. */
    quiet?: boolean;
  };
  /** Copy beside a main write; absent when Copy is the main action. */
  copy?: { onCopy: () => void; disabled: boolean };
  /** The other ways to use the result, behind the split button's chevron. */
  alternatives: MenuEntry[];
  toggleRef: RefObject<HTMLButtonElement | null>;
  onDiscard: () => void;
  discardDisabled: boolean;
  /** Short lines on what a write does and what gets sent, one per line. */
  notes: string[];
  /** A message about the last action, such as 结果已复制。 */
  notice?: ReactNode;
}

/** The result's actions: one split button, Copy, 放弃, and what writing does. */
export function ActionFooter({
  primary,
  copy,
  alternatives,
  toggleRef,
  onDiscard,
  discardDisabled,
  notes,
  notice,
}: ActionFooterProps) {
  return (
    <div className="action-footer" role="group" aria-label={t('写入', 'Write')}>
      {notice}
      <div className="action-footer__row">
        {primary && (
          <SplitButton
            label={primary.label}
            variant={primary.quiet ? 'secondary' : 'primary'}
            icon={primary.icon}
            onClick={primary.onClick}
            disabled={primary.disabled}
            menuLabel={t('更多写入方式', 'More ways to write')}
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
        <Button
          variant="subtle"
          className="action-footer__discard"
          onClick={onDiscard}
          disabled={discardDisabled}
        >
          {t('放弃', 'Discard')}
        </Button>
      </div>
      {notes.map((note) => (
        <p key={note} className="action-footer__note">
          {note}
        </p>
      ))}
    </div>
  );
}
