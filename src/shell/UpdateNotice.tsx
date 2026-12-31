import type { ReactNode } from 'react';
import { reloadPage } from '../core/updates';
import { APP_VERSION } from '../core/version';
import { getUiLanguage, t } from '../i18n';
import { Button } from '../ui/Button';
import { MessageBar, type MessageIntent } from '../ui/MessageBar';
import type { NextTime } from './useKept';
import type { Updates } from './useUpdates';

/** Where a person can download the app without this one. */
const SITE = 'kobe8bryant24lakers.github.io/triobridge-ai';

/** Why an update, or a look for one, didn't work. */
export function updateProblem(error: string): string {
  if (error === 'unreachable')
    return t(
      '无法连接 GitHub。请检查网络后重试。',
      'GitHub couldn’t be reached. Check your connection and try again.',
    );
  if (error === 'damaged' || error === 'untrusted')
    return t(
      `下载的内容未通过校验，没有安装。请稍后重试，或从官网下载：${SITE}`,
      `The download didn’t pass its check, so it wasn’t installed. Try again later, or download it from ${SITE}`,
    );
  return t(
    `更新没有装上，你用的仍是 ${APP_VERSION}。可以重试，或从官网下载：${SITE}`,
    `The update couldn’t be installed. You still have ${APP_VERSION}. Try again, or download it from ${SITE}`,
  );
}

const megabytes = (bytes: number) => Math.round(bytes / 1e6);

function afterwards(kind: Updates['kind'], nextTime?: NextTime): string {
  if (kind === 'windows')
    return t(
      '下载完成后，请关闭 Word、Excel、PowerPoint 和三桥 AI，更新会自动安装。',
      'Once it has downloaded, close Word, Excel, PowerPoint and TrioBridge AI, and it installs by itself.',
    );
  if (nextTime === 'back')
    return kind === 'window'
      ? t(
          '更新后窗口会重新打开，接着显示这次对话。',
          'The window opens again afterwards, with this conversation.',
        )
      : t(
          '更新后窗格会重新载入，接着显示这次对话。',
          'The pane loads again afterwards, with this conversation.',
        );
  if (nextTime === 'listed')
    return kind === 'window'
      ? t(
          '更新后窗口会重新打开，这次对话可以在“历史对话”里找到。',
          'The window opens again afterwards. This conversation will be under Conversation history.',
        )
      : t(
          '更新后窗格会重新载入，这次对话可以在“历史对话”里找到。',
          'The pane loads again afterwards. This conversation will be under Conversation history.',
        );
  return kind === 'window'
    ? t(
        '更新后窗口会重新打开，当前对话不会保留。',
        'The window opens again afterwards. This conversation isn’t kept.',
      )
    : t(
        '更新后窗格会重新载入，当前对话不会保留。',
        'The pane loads again afterwards. This conversation isn’t kept.',
      );
}

/**
 * A newer version, an update that is under way, or one that has just been made; null when there
 * is nothing to say. Above the work page it can be put off, and in Settings it is always there.
 */
export function updateNotice(
  updates: Updates,
  {
    busy,
    settings = false,
    nextTime,
  }: {
    busy: boolean;
    settings?: boolean;
    /** Where the conversation in the pane is once it has loaded anew. */
    nextTime?: NextTime;
  },
): ReactNode {
  const { state, kind } = updates;
  const { latest = '', installing } = state;
  const news = state.summary?.[getUiLanguage() === 'en' ? 'en' : 'zh'];
  const bar = (
    children: ReactNode,
    { intent = 'info', onDismiss }: { intent?: MessageIntent; onDismiss?: () => void } = {},
  ) => (
    <MessageBar
      intent={intent}
      className="update-notice"
      onDismiss={settings ? undefined : onDismiss}
    >
      {children}
    </MessageBar>
  );

  if (installing) {
    const { done, size } = installing;
    if (installing.step === 'installing')
      return bar(<strong>{t(`正在安装 ${latest}…`, `Installing ${latest}…`)}</strong>);
    return bar(
      <>
        <strong>{t(`正在下载 ${latest}…`, `Downloading ${latest}…`)}</strong>
        {size && (
          <div className="update-notice__progress">
            <progress aria-label={t('下载进度', 'Download')} value={done ?? 0} max={size} />
            <span aria-hidden="true">
              {t(
                `${megabytes(done ?? 0)} / ${megabytes(size)} MB`,
                `${megabytes(done ?? 0)} of ${megabytes(size)} MB`,
              )}
            </span>
          </div>
        )}
      </>,
    );
  }
  if (updates.outdated)
    return bar(
      <>
        {t(
          `三桥 AI 已更新到 ${state.version}。重新载入窗格即可使用，`,
          `TrioBridge AI was updated to ${state.version}. Load the pane again to use it. `,
        )}
        {nextTime === 'back'
          ? t('这次对话会接着显示。', 'This conversation comes back.')
          : nextTime === 'listed'
            ? t(
                '这次对话可以在“历史对话”里找到。',
                'This conversation will be under Conversation history.',
              )
            : t('当前对话不会保留。', 'This conversation isn’t kept.')}
        <div className="update-notice__actions">
          <Button size="compact" disabled={busy} onClick={reloadPage}>
            {t('重新载入', 'Load again')}
          </Button>
        </div>
      </>,
    );
  if (state.waiting)
    return bar(
      t(
        `${latest} 已准备好。请保存文档，然后关闭 Word、Excel、PowerPoint 和三桥 AI，更新会自动安装。`,
        `${latest} is ready. Save your documents, then close Word, Excel, PowerPoint and TrioBridge AI. The update installs by itself.`,
      ),
    );
  if (updates.failed)
    return bar(
      <>
        {updateProblem(updates.failed)}
        <div className="update-notice__actions">
          <Button size="compact" disabled={busy} onClick={() => void updates.install()}>
            {t('重试', 'Try again')}
          </Button>
        </div>
      </>,
      { intent: 'error', onDismiss: updates.dismiss },
    );
  if (state.available && (settings || !updates.later))
    return bar(
      <>
        <strong>{t(`三桥 AI ${latest} 已发布。`, `TrioBridge AI ${latest} is available.`)}</strong>
        {t(`你用的是 ${APP_VERSION}。`, ` You have ${APP_VERSION}.`)}
        {news && <p>{news}</p>}
        <p className="update-notice__after">{afterwards(kind, nextTime)}</p>
        <div className="update-notice__actions">
          <Button
            variant="primary"
            size="compact"
            disabled={busy}
            onClick={() => void updates.install()}
          >
            {t('更新', 'Update')}
          </Button>
          {!settings && (
            <Button variant="subtle" size="compact" onClick={updates.postpone}>
              {t('以后再说', 'Later')}
            </Button>
          )}
        </div>
      </>,
    );
  if (updates.updated && !settings)
    return bar(
      <>
        {t(`已更新到 ${APP_VERSION}。`, `Updated to ${APP_VERSION}. `)}
        {news}
      </>,
      { intent: 'success', onDismiss: updates.dismiss },
    );
  return null;
}
