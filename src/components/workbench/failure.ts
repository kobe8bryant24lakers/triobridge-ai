import { isSharedProfile, ModelError } from '../../core/model-client';
import type { RuntimeModelProfile } from '../../core/types';
import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { officeError } from '../../office/bridge';
import type { SettingsFix } from '../settings/ConnectionForm';

/** A run that failed or was stopped, as it was caught, so its words follow the language. */
export interface RunFailure {
  error: unknown;
  stopped: boolean;
  /** The model it asked, to tell when that has changed since. */
  model?: RuntimeModelProfile;
}

export interface FailureView {
  /** What went wrong, in a few words; none when the message says it all. */
  title?: string;
  /** What to do about it, or the message itself. */
  detail: string;
  /** Where the settings that may be the cure are. */
  fix?: SettingsFix;
  /** Trying again is the likelier cure, so it comes first. */
  retryLeads: boolean;
}

/** Statuses that say the address, the format or the model ID is wrong. */
const WRONG_SETTINGS = [400, 404, 405, 422];

/** What went wrong and what to do, from the error a run threw. */
export function describeFailure(error: unknown): FailureView {
  const detail = uiMessage(officeError(error));
  if (!(error instanceof ModelError)) return { detail, retryLeads: true };
  const { code, status } = error;
  if (error.local)
    return {
      title: t('本机服务没有完成请求', "This computer's model service couldn't do it"),
      detail,
      fix: 'settings',
      retryLeads: false,
    };
  if (status === 401)
    return {
      title: t('API Key 无效或已过期', 'The API key is invalid or has expired'),
      detail: t(
        '更新密钥后回到这里，点“重试”会按原来的要求再发一次。',
        'Update the key, then come back and choose Try again to send the same request.',
      ),
      fix: 'key',
      retryLeads: false,
    };
  if (code === 'auth')
    return {
      title: t('这个密钥不能使用该模型', "This key can't use this model"),
      detail,
      fix: 'settings',
      retryLeads: false,
    };
  if (code === 'config' || (status && WRONG_SETTINGS.includes(status)))
    return {
      title: t('模型设置需要检查', 'Check the model settings'),
      detail,
      fix: 'settings',
      retryLeads: false,
    };
  if (status === 402)
    return {
      title: t('模型服务的余额不足', 'No credit left with the model service'),
      detail: t(
        '到模型服务充值后回到这里，点“重试”会按原来的要求再发一次。',
        'Add credit there, then come back and choose Try again to send the same request.',
      ),
      retryLeads: true,
    };
  if (code === 'rate')
    return {
      title: t('请求太频繁，或额度已用完', 'Too many requests, or no credit left'),
      detail: t(
        '稍等片刻再试。如果一直这样，请到模型服务查看额度。',
        'Wait a moment and try again. If it keeps happening, check your credit with the model service.',
      ),
      retryLeads: true,
    };
  if (code === 'timeout')
    return {
      title: t('模型没有及时回复', 'The model took too long'),
      detail,
      fix: 'settings',
      retryLeads: true,
    };
  if (code === 'network')
    return {
      title: t('连不上模型服务', "Can't reach the model service"),
      detail,
      fix: 'settings',
      retryLeads: true,
    };
  if (status)
    return {
      title: t('模型服务出错了', 'The model service had a problem'),
      detail,
      retryLeads: true,
    };
  return {
    title: t('模型的回复不能用', "The reply can't be used"),
    detail,
    retryLeads: true,
  };
}

/** Whether a request now would go to a model set up differently from the one asked before. */
export function modelChanged(before?: RuntimeModelProfile, now?: RuntimeModelProfile): boolean {
  if (before === now) return false;
  if (!before || !now) return true;
  // The shared edition never shows a page its keys: a new one comes with a new revision.
  const key = (profile: RuntimeModelProfile) =>
    isSharedProfile(profile) ? profile.revision : profile.apiKey;
  return (
    key(before) !== key(now) ||
    (['id', 'baseUrl', 'apiFormat', 'model', 'timeoutSeconds'] as const).some(
      (field) => before[field] !== now[field],
    )
  );
}
