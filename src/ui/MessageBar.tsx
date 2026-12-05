import type { ReactNode } from 'react';
import { t } from '../i18n';
import { IconButton } from './Button';
import { cx } from './cx';
import { AlertCircle, CheckCheck, Info, Warning, X } from './icons';

export type MessageIntent = 'info' | 'success' | 'warning' | 'error';

const ICONS = { info: Info, success: CheckCheck, warning: Warning, error: AlertCircle };

/** An inline message bar. Errors are alerts; everything else is a polite status. */
export function MessageBar({
  intent,
  children,
  onDismiss,
  className,
}: {
  intent: MessageIntent;
  children: ReactNode;
  onDismiss?: () => void;
  className?: string;
}) {
  const Icon = ICONS[intent];
  return (
    <div
      role={intent === 'error' ? 'alert' : 'status'}
      className={cx('ui-message-bar', `ui-message-bar--${intent}`, className)}
    >
      <Icon size={16} className="ui-message-bar__icon" />
      <div className="ui-message-bar__body">{children}</div>
      {onDismiss && (
        <IconButton
          size="compact"
          label={t('关闭', 'Dismiss')}
          icon={<X size={16} />}
          onClick={onDismiss}
        />
      )}
    </div>
  );
}
