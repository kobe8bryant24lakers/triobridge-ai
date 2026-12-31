import { APP_VERSION } from '../../core/version';
import { getUiLanguage, t } from '../../i18n';
import { updateNotice, updateProblem } from '../../shell/UpdateNotice';
import type { NextTime } from '../../shell/useKept';
import type { Updates } from '../../shell/useUpdates';
import { Button } from '../../ui/Button';
import { MessageBar } from '../../ui/MessageBar';

const when = (time: number) =>
  new Date(time).toLocaleString(getUiLanguage(), {
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });

/** The version, and in an installed copy what there is to know about newer ones. */
export function AboutSection({
  updates,
  busy,
  nextTime,
}: {
  updates?: Updates;
  busy: boolean;
  /** Where the conversation in the pane is once it has loaded anew. */
  nextTime?: NextTime;
}) {
  const state = updates?.state;
  return (
    <section className="settings-section settings-about" aria-labelledby="about-title">
      <h2 id="about-title">{t('关于', 'About')}</h2>
      <div className="settings-about__version">
        <div>
          <p>TrioBridge AI {APP_VERSION}</p>
          {state?.checkedAt && !state.available && !updates?.checkFailed && (
            <p className="field-help">
              {t('已是最新版本 · 检查于 ', 'You have the newest version. Checked on ')}
              {when(state.checkedAt)}
            </p>
          )}
        </div>
        {updates && !updates.outdated && !state?.installing && !state?.waiting && (
          <Button size="compact" disabled={updates.checking} onClick={() => void updates.check()}>
            {updates.checking ? t('正在检查…', 'Checking…') : t('检查更新', 'Check for updates')}
          </Button>
        )}
      </div>
      {updates && (
        <>
          {updates.checkFailed && (
            <MessageBar intent="error">{updateProblem(updates.checkFailed)}</MessageBar>
          )}
          {updateNotice(updates, { busy, settings: true, nextTime })}
          <label className="checkbox-label">
            <input
              type="checkbox"
              checked={updates.state.daily}
              onChange={(event) => void updates.setDaily(event.target.checked)}
            />
            {t('每天自动检查一次新版本', 'Look for a newer version once a day')}
          </label>
          <p className="field-help">
            {t(
              '只从 GitHub 读取最新版本的信息，不发送与你有关的任何内容。',
              'It reads about the latest version from GitHub and sends nothing about you.',
            )}
          </p>
        </>
      )}
    </section>
  );
}
