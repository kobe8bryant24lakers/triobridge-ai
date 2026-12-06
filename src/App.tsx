import { isUiLanguage, t, useUiLanguage } from './i18n';
import { uiMessage } from './i18n-errors';
import { nativeWorkbench } from './offline/transport';
import { useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import { ChevronRight } from './ui/icons';
import { MessageBar } from './ui/MessageBar';
import { AppHeader, type Page } from './shell/AppHeader';
import { useWideLayout } from './shell/useWideLayout';
import { ModelSettings } from './components/ModelSettings';
import { Workbench } from './components/Workbench';
import { Conversation } from './components/Conversation';
import { WordTextPreview } from './components/WordTextPreview';
import { HOST_NAMES } from './core/tasks';
import { APP_VERSION } from './core/version';
import { createProfileController, type LocalProfileState } from './core/profile-store';
import type { HostBridge, HostKind } from './core/types';
import { createDemoBridge } from './office/demo';
import type { DemoScenario } from './office/complex-samples';
import type { PresentationMode } from './components/PresentationWorkspace';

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
  const [presentationMode, setPresentationMode] = useState<PresentationMode>('generate');
  const profileController = useMemo(() => createProfileController(), []);
  const profiles = useSyncExternalStore(profileController.subscribe, profileController.getSnapshot);
  useEffect(() => {
    profileController.start();
    return () => profileController.stop();
  }, [profileController]);
  const [workBusy, setWorkBusy] = useState(false);
  const [conversationBusy, setConversationBusy] = useState(false);
  const busy = workBusy || conversationBusy;
  const [demoDocument, setDemoDocument] = useState('');
  const [demoScenario, setDemoScenario] = useState<DemoScenario>('basic');
  const bridge = useMemo(
    () => officeBridge || createDemoBridge(host, setDemoDocument, demoScenario),
    [host, officeBridge, demoScenario],
  );
  useEffect(() => () => bridge.dispose?.(), [bridge]);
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
  function navigate(next: Page) {
    scrollMemory.current[page] = scrollRoot().scrollTop;
    focusHeading.current = true;
    setPage(next);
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
  return (
    <div className="app-shell">
      <a className="skip-link" href="#main">
        {t('跳到工作区', 'Skip to workspace')}
      </a>
      <AppHeader
        page={page}
        wide={wide}
        busy={busy}
        onNavigate={navigate}
        nextLanguage={nextLanguage}
        savingLanguage={savingLanguage}
        onToggleLanguage={() => void chooseLanguage(nextLanguage)}
        hosts={officeBridge ? undefined : { current: host, onSwitch: switchHost }}
        startRef={setStartSlot}
        endRef={setEndSlot}
      />
      {(languageSaveFailed || profiles.warning) && (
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
        </div>
      )}
      <main id="main" className="main-content">
        {page === 'settings' ? (
          <>
            <ModelSettings
              state={profiles}
              onSave={save}
              sharedActions={profileController.actions}
            />
            <section className="settings-about" aria-labelledby="about-title">
              <h2 id="about-title">{t('关于', 'About')}</h2>
              <p>TrioBridge AI {APP_VERSION}</p>
            </section>
          </>
        ) : page === 'help' ? (
          <section className="help-page">
            <h1 id="page-title-help" className="sr-only" tabIndex={-1}>
              {t('使用指南', 'User guide')}
            </h1>
            <p>
              {t(
                '支持 Mac 与 Windows，不要求订阅 Microsoft 365。永久授权版 Office 的可用功能由版本和运行环境决定。',
                'Available for desktop Office on Windows and Mac. Available Office features depend on the installed version and runtime. A Microsoft 365 subscription is optional.',
              )}
            </p>
            <ol className="help-steps">
              <li>
                <h2>{t('连接模型', 'Connect a model')}</h2>
                <p>
                  {t(
                    '在模型设置中填写服务地址和模型 ID。使用本机 API 时，按推理服务选择 OpenAI（Chat Completions）或 Claude（Anthropic Messages）。例如，基础地址可以填 http://127.0.0.1:8001/v1。按需填写 API Key，然后点击“连接并保存”。',
                    'In Model Settings, enter the service URL and model ID. Choose OpenAI (Chat Completions) or Claude (Anthropic Messages) to match your service. A local base URL might be http://127.0.0.1:8001/v1. Enter an API key if required, then choose Connect and Save.',
                  )}
                </p>
              </li>
              <li>
                <h2>{t('提供上下文', 'Choose the source')}</h2>
                <p>
                  {t(
                    'Word / Excel 可读取选区。PowerPoint 可选择本地素材目录，或读取选中页面、整份演示稿。素材先在本机解析，点击生成时才发送勾选内容；图片理解需另外开启。',
                    'In Word or Excel, read the selection. In PowerPoint, choose source files or read selected slides or the entire deck. Files are parsed locally. Generation sends the checked sources to your model. Turn on image analysis separately to include image content.',
                  )}
                </p>
              </li>
              <li>
                <h2>{t('检查后写入', 'Review and write')}</h2>
                <p>
                  {t(
                    '选择任务并生成预览。可以编辑结果，核对目标位置后确认写入。Word 报告支持章节和表格；Excel 可写入单个公式，或创建独立的数据工作表。PPT 支持生成带图表的可编辑整稿，也能调整已有页面的文字、样式和位置。',
                    'Choose a task and generate a preview. Review and edit the result, then confirm the destination. Word reports can contain sections and tables. Excel can write a formula or create a worksheet. PowerPoint can generate editable decks with charts or change slide text, style and position.',
                  )}
                </p>
              </li>
            </ol>
            <h2>{t('从桌面 Office 打开', 'Open from desktop Office')}</h2>
            <p>
              {t(
                'Windows 在“三桥 AI”功能区选择“打开侧边栏”或“打开独立窗口”。Mac 在当前应用的“服务”菜单打开独立窗口，启用内嵌窗格后也可从“我的加载项”打开。 首次读写文档时，macOS 可能请求允许工作台控制该应用。',
                'On Windows, use the TrioBridge AI ribbon to open the pane or a separate window. On Mac, use the Services menu for a standalone window, or My Add-ins after enabling the task pane. macOS may ask permission to control the Office app on first use.',
              )}
            </p>
            <h2>{t('本地模型与隐私', 'Local models and privacy')}</h2>
            <p>
              {t(
                '工作台从安装包读取页面。模型请求发往你设置的 API，本机推理需要先运行你自己的模型。 Word、Excel 和 PowerPoint 共用当前系统账户下的模型列表和选择。',
                'The workbench loads its interface from the installed package. Model requests go to the API you configure. Start your local model server before using it. The three Office apps share the current account’s model list and selection.',
              )}
            </p>
            <p>
              {t(
                '密钥保存在 macOS 钥匙串或 Windows 凭据管理器中。导出配置只包含模型设置。',
                'Keys are stored in macOS Keychain or Windows Credential Manager. Exported profiles contain model settings.',
              )}
            </p>
            {!nativeWorkbench() && (
              <a
                className="doc-link"
                href="https://github.com/kobe8bryant24lakers/triobridge-ai#readme"
                target="_blank"
                rel="noreferrer"
              >
                {t('安装说明与兼容性文档', 'Installation and compatibility')}{' '}
                <ChevronRight size={16} />
              </a>
            )}
          </section>
        ) : null}
        <div hidden={page !== 'conversation'}>
          <Conversation
            host={host}
            profiles={profiles}
            visible={page === 'conversation'}
            onChooseModel={(id) => profileController.activate(id)}
            onSettings={() => navigate('settings')}
            onBusyChange={setConversationBusy}
          />
        </div>
        <div hidden={page !== 'work'}>
          <Workbench
            key={`${host}-${demoScenario}`}
            bridge={bridge}
            profiles={profiles}
            onChooseModel={(id) => profileController.activate(id)}
            onSettings={() => navigate('settings')}
            onBusyChange={setWorkBusy}
            header={page === 'work' ? { wide, start: startSlot, end: endSlot } : null}
            demoScenario={demoScenario}
            presentationMode={presentationMode}
            onPresentationModeChange={setPresentationMode}
            onDemoScenarioChange={(next) => {
              setDemoScenario(next);
              setDemoDocument('');
            }}
          />
          {demoDocument && (
            <details className="demo-document">
              <summary>
                {t('查看模拟文档 · 已应用的内容', 'Demo document · applied changes')}
              </summary>
              {host === 'word' ? (
                <WordTextPreview text={demoDocument} data-theme="light" />
              ) : (
                <pre data-theme="light">{demoDocument}</pre>
              )}
            </details>
          )}
        </div>
      </main>
    </div>
  );
}
