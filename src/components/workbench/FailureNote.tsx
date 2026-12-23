import type { Ref } from 'react';
import { t } from '../../i18n';
import type { RuntimeModelProfile } from '../../core/types';
import { Button } from '../../ui/Button';
import { cx } from '../../ui/cx';
import { AlertCircle, CheckCheck, Info, KeyRound } from '../../ui/icons';
import type { SettingsFix } from '../settings/ConnectionForm';
import { describeFailure, modelChanged, type RunFailure } from './failure';

export interface FailureNoteProps {
  failure: RunFailure;
  /** The model a new try would ask. */
  model?: RuntimeModelProfile;
  /** Runs the same request again; none for what can't be, such as a write. */
  onRetry?: () => void;
  retryDisabled: boolean;
  onSettings: (fix: SettingsFix) => void;
  retryRef?: Ref<HTMLButtonElement>;
  /** Above a card's own buttons, which still work: outlined, so the card keeps one solid one. */
  inFooter?: boolean;
}

/** Why a card is stuck: what went wrong, what to do, and the button that does it. */
export function FailureNote({
  failure,
  model,
  onRetry,
  retryDisabled,
  onSettings,
  retryRef,
  inFooter,
}: FailureNoteProps) {
  const { title, detail, fix, retryLeads } = describeFailure(failure.error);
  // The settings it blames are no longer those: what is left is to try again.
  const settled = !failure.stopped && Boolean(fix && model) && modelChanged(failure.model, model);
  const size = inFooter ? 'compact' : 'default';
  const retry = (leads: boolean) =>
    onRetry && (
      <Button
        key="retry"
        ref={retryRef}
        variant={leads && !inFooter ? 'primary' : 'secondary'}
        size={size}
        onClick={onRetry}
        disabled={retryDisabled}
      >
        {t('重试', 'Try again')}
      </Button>
    );
  const settings = fix && !settled && (
    <Button
      key="settings"
      variant={!retryLeads && !inFooter ? 'primary' : 'secondary'}
      size={size}
      icon={fix === 'key' && <KeyRound size={16} />}
      onClick={() => onSettings(fix)}
    >
      {fix === 'key' ? t('更新密钥', 'Update the key') : t('模型设置', 'Model settings')}
    </Button>
  );
  if (failure.stopped)
    return (
      <div className={cx('failure failure--stopped', inFooter && 'failure--footer')}>
        <Info size={16} className="failure__icon" />
        <p role="status" className="failure__detail">
          {inFooter
            ? t('已停止，之前的内容仍保留。', 'Stopped. What was here is kept.')
            : t('已停止。', 'Stopped.')}
        </p>
        {retry(false)}
      </div>
    );
  const Title = inFooter ? 'p' : 'h2';
  const Icon = settled ? CheckCheck : AlertCircle;
  const heading = settled ? t('模型设置已更新', 'The model settings have changed') : title;
  return (
    <div
      className={cx(
        'failure',
        inFooter && 'failure--footer',
        settled && 'failure--settled',
        !heading && 'failure--plain',
      )}
    >
      <Icon size={inFooter || !heading ? 16 : 20} className="failure__icon" />
      <div className="failure__body">
        <div role={settled ? 'status' : 'alert'}>
          {heading && <Title className="failure__title">{heading}</Title>}
          <p className="failure__detail">
            {settled
              ? t('点“重试”会按原来的要求再发一次。', 'Choose Try again to send the same request.')
              : detail}
          </p>
        </div>
        {(onRetry || settings) && (
          <div className="failure__actions">
            {settled || retryLeads ? [retry(true), settings] : [settings, retry(false)]}
          </div>
        )}
      </div>
    </div>
  );
}
