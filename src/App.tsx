import { isUiLanguage, t, useUiLanguage } from './i18n';
import { uiMessage } from './i18n-errors';
import { GuidePage } from './components/GuidePage';
import { HistoryPage } from './components/HistoryPage';
import { useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import { Button } from './ui/Button';
import { MessageBar } from './ui/MessageBar';
import { AppHeader, type Page } from './shell/AppHeader';
import { useWideLayout } from './shell/useWideLayout';
import { updateNotice } from './shell/UpdateNotice';
import { useKept } from './shell/useKept';
import { useUpdates } from './shell/useUpdates';
import { ModelSettings } from './components/ModelSettings';
import { AboutSection } from './components/settings/AboutSection';
import type { SettingsFix } from './components/settings/ConnectionForm';
import { Assistant } from './components/assistant/Assistant';
import { DemoDocument } from './components/DemoDocument';
import { DemoWorkbook } from './components/DemoWorkbook';
import { WordTextPreview } from './components/WordTextPreview';
import { HOST_NAMES } from './core/tasks';
import { createProfileController, type LocalProfileState } from './core/profile-store';
import type { HostBridge, HostKind } from './core/types';
import { createDemoBridge } from './office/demo';
import type { MemoryDocument } from './document/memory';
import type { MemoryWorkbook } from './workbook/memory';
import type { DemoScenario } from './office/complex-samples';

interface Props {
  officeBridge?: HostBridge;
}

export default function App({ officeBridge }: Props) {
  const [host, setHost] = useState<HostKind>(() => {
    const demoHost = new URLSearchParams(window.location.search).get('demo-host');
    return (
      officeBridge?.host || (demoHost === 'excel' || demoHost === 'powerpoint' ? demoHost : 'word')
    );
  });
  const language = useUiLanguage();
  const wide = useWideLayout();
  const [savingLanguage, setSavingLanguage] = useState(false);
  const [languageSaveFailed, setLanguageSaveFailed] = useState(false);
  const [page, setPage] = useState<Page>('work');
  // The workbench renders its task switcher and model menu into these header slots.
  const [startSlot, setStartSlot] = useState<HTMLElement | null>(null);
  const [endSlot, setEndSlot] = useState<HTMLElement | null>(null);
  const nextLanguage = language === 'en' ? 'zh-CN' : 'en';
  const profileController = useMemo(() => createProfileController(), []);
  const profiles = useSyncExternalStore(profileController.subscribe, profileController.getSnapshot);
  useEffect(() => {
    profileController.start();
    return () => profileController.stop();
  }, [profileController]);
  const [busy, setBusy] = useState(false);
  const updates = useUpdates();
  const [demoDocument, setDemoDocument] = useState('');
  const [demoScenario, setDemoScenario] = useState<DemoScenario>('basic');
  // ?demo-office=older shows what a Word or Excel has that can't give its whole file.
  const [older] = useState(
    () => new URLSearchParams(window.location.search).get('demo-office') === 'older',
  );
  const bridge = useMemo(
    () => officeBridge || createDemoBridge(host, setDemoDocument, demoScenario, older),
    [host, officeBridge, demoScenario, older],
  );
  useEffect(() => () => bridge.dispose?.(), [bridge]);
  // What was said and saved before, where this is an installed copy.
  const kept = useKept(bridge);
  useEffect(() => {
    document.documentElement.lang = language;
    document.title = officeBridge
      ? t(HOST_NAMES[host] + ' 工作台 · 三桥 AI', HOST_NAMES[host] + ' Workbench · TrioBridge AI')
      : t('三桥 AI · 办公工作台', 'TrioBridge AI · Office Workbench');
  }, [language, host, officeBridge]);
  async function chooseLanguage(value: string) {
    if (!isUiLanguage(value)) return;
    setSavingLanguage(true);
    setLanguageSaveFailed(false);
    try {
      await profileController.chooseLanguage(value);
    } catch {
      setLanguageSaveFailed(true);
    } finally {
      setSavingLanguage(false);
    }
  }
  function save(next: LocalProfileState) {
    profileController.saveLocal(next);
  }
  // Each page keeps its own scroll position; a page not visited yet opens at the top.
  const scrollMemory = useRef<Partial<Record<Page, number>>>({});
  const scrollRoot = () => document.scrollingElement ?? document.documentElement;
  // After navigating (never on first load), focus moves to the new page's h1, so a screen
  // reader announces the page and the keyboard continues from its top.
  const focusHeading = useRef(false);
  // What Settings was opened to fix, from a card that couldn't run, and how many connections
  // made there have led back: each one puts the focus where the work goes on.
  const [fix, setFix] = useState<SettingsFix>();
  const [returned, setReturned] = useState(0);
  function navigate(next: Page, focus = true) {
    scrollMemory.current[page] = scrollRoot().scrollTop;
    focusHeading.current = focus;
    setFix(undefined);
    setPage(next);
    // Another window may have added to it.
    if (next === 'history') kept?.reload().catch(() => {});
  }
  function openSettings(toFix?: SettingsFix) {
    // Settings puts the focus in the key itself when that is what needs fixing.
    navigate('settings', toFix !== 'key');
    setFix(toFix);
  }
  function backConnected() {
    navigate('work', false);
    setReturned((count) => count + 1);
  }
  useLayoutEffect(() => {
    scrollRoot().scrollTop = scrollMemory.current[page] ?? 0;
  }, [page]);
  useEffect(() => {
    if (!focusHeading.current) return;
    focusHeading.current = false;
    // preventScroll keeps the page's remembered scroll position.
    document.getElementById(`page-title-${page}`)?.focus({ preventScroll: true });
  }, [page]);
  function switchHost(next: HostKind) {
    if (next === host) {
      navigate('work');
      return;
    }
    setHost(next);
    setDemoDocument('');
    // The new app's workbench starts fresh at the top.
    delete scrollMemory.current.work;
    if (page === 'work') scrollRoot().scrollTop = 0;
    else navigate('work');
  }
  // The browser demo's file: Word's and Excel's are there to be looked at, a deck once it changed.
  const isDemo = bridge.mode === 'demo';
  const demo =
    isDemo && bridge.workbook ? (
      <DemoWorkbook key={demoScenario} book={bridge.workbook as MemoryWorkbook} />
    ) : isDemo && bridge.document ? (
      <DemoDocument key={demoScenario} doc={bridge.document as MemoryDocument} />
    ) : (
      demoDocument && (
        <details className="demo-document">
          <summary>{t('查看模拟文档 · 已应用的内容', 'Demo document · applied changes')}</summary>
          {host === 'word' ? (
            <WordTextPreview text={demoDocument} data-theme="light" />
          ) : (
            <pre data-theme="light">{demoDocument}</pre>
          )}
        </details>
      )
    );
  // Settings says the same under About.
  const notice =
    updates && page !== 'settings' && updateNotice(updates, { busy, nextTime: kept?.nextTime });
  const news = kept?.news && page === 'work' && (
    <MessageBar intent="info" onDismiss={kept.dismissNews}>
      {kept.nextTime === 'back'
        ? t(
            '对话会保留在这台电脑上，下次打开这个文件可以接着说。',
            'Conversations are kept on this computer now, so you can go on with this one the next time you open the file.',
          )
        : t(
            '对话会保留在这台电脑上，以后可以在“历史对话”里找到。',
            'Conversations are kept on this computer now. This one will be under Conversation history.',
          )}
      <div className="update-notice__actions">
        <Button size="compact" disabled={busy} onClick={() => navigate('history')}>
          {t('查看或关闭', 'See or turn off')}
        </Button>
      </div>
    </MessageBar>
  );
  // The work page: the assistant, for every app.
  const workProps = {
    bridge,
    profiles,
    onChooseModel: (id: string) => profileController.activate(id),
    onSettings: openSettings,
    returned,
    onBusyChange: setBusy,
    kept,
    header: page === 'work' ? { wide, start: startSlot, end: endSlot } : null,
    demoScenario,
    onDemoScenarioChange: (next: DemoScenario) => {
      setDemoScenario(next);
      setDemoDocument('');
    },
  };
  return (
    <div className="app-shell">
      <a className="skip-link" href="#main">
        {t('跳到工作区', 'Skip to workspace')}
      </a>
      <AppHeader
        page={page}
        wide={wide}
        busy={busy}
        history={Boolean(kept)}
        onNavigate={navigate}
        nextLanguage={nextLanguage}
        savingLanguage={savingLanguage}
        onToggleLanguage={() => void chooseLanguage(nextLanguage)}
        hosts={officeBridge ? undefined : { current: host, onSwitch: switchHost }}
        startRef={setStartSlot}
        endRef={setEndSlot}
      />
      {(languageSaveFailed || profiles.warning || notice || news) && (
        <div className="app-messages">
          {languageSaveFailed && (
            <MessageBar intent="warning">
              {t(
                '此窗口已切换语言。未能保存到本机共享设置，请检查本机服务。',
                'The language changed in this window. Check the local service to save it for other Office windows.',
              )}
            </MessageBar>
          )}
          {profiles.warning && (
            <MessageBar intent="error">{uiMessage(profiles.warning)}</MessageBar>
          )}
          {notice}
          {news}
        </div>
      )}
      <main id="main" className="main-content" data-page={page}>
        {page === 'settings' ? (
          <>
            <ModelSettings
              state={profiles}
              onSave={save}
              sharedActions={profileController.actions}
              fix={fix}
              onConnected={backConnected}
            />
            <AboutSection updates={updates} busy={busy} nextTime={kept?.nextTime} />
          </>
        ) : page === 'help' ? (
          <GuidePage />
        ) : page === 'history' && kept ? (
          <HistoryPage kept={kept} busy={busy} onOpened={() => navigate('work')} />
        ) : null}
        <div className="work-page" hidden={page !== 'work'}>
          <Assistant key={`${host}-${demoScenario}`} {...workProps} after={demo} />
        </div>
      </main>
    </div>
  );
}
