import { useCallback, useState } from 'react';
import { HOST_NAMES } from '../core/tasks';
import type { HostKind } from '../core/types';
import { t, type UiLanguage } from '../i18n';
import { Button, IconButton } from '../ui/Button';
import {
  ArrowLeft,
  BookOpen,
  FileText,
  Grid2X2,
  History,
  Languages,
  MoreHorizontal,
  Presentation,
  Settings2,
} from '../ui/icons';
import { Mark } from '../ui/Mark';
import { MenuButton, type MenuEntry } from '../ui/MenuButton';
import { useEdgeFade } from './useEdgeFade';

export type Page = 'work' | 'history' | 'settings' | 'help';

const HOSTS: HostKind[] = ['word', 'excel', 'powerpoint'];
const HOST_ICONS = { word: FileText, excel: Grid2X2, powerpoint: Presentation };

// Short visible labels in the top bar; each accessible name is the full page name,
// which contains the short label.
const PAGES = [
  {
    page: 'history',
    Icon: History,
    short: () => t('历史', 'History'),
    name: () => t('历史对话', 'Conversation history'),
  },
  {
    page: 'settings',
    Icon: Settings2,
    short: () => t('设置', 'Settings'),
    name: () => t('模型设置', 'Model settings'),
  },
  {
    page: 'help',
    Icon: BookOpen,
    short: () => t('指南', 'Guide'),
    name: () => t('使用指南', 'User guide'),
  },
] as const;

export interface AppHeaderProps {
  page: Page;
  wide: boolean;
  busy: boolean;
  /** Conversations are kept here, and have a page. */
  history?: boolean;
  onNavigate: (page: Page) => void;
  nextLanguage: UiLanguage;
  savingLanguage: boolean;
  onToggleLanguage: () => void;
  /** The browser demo's app choice; absent inside Office, where the app is fixed. */
  hosts?: { current: HostKind; onSwitch: (host: HostKind) => void };
  startRef: (element: HTMLElement | null) => void;
  endRef: (element: HTMLElement | null) => void;
}

/**
 * The app header: a 48px pane header, or a 44px top bar from 960px. On the work page it
 * holds two slots the workbench fills (task switcher, model); other pages show back and
 * a title. Pages, apps and the language sit in an overflow menu in the pane.
 */
export function AppHeader({
  page,
  wide,
  busy,
  history = false,
  onNavigate,
  nextLanguage,
  savingLanguage,
  onToggleLanguage,
  hosts,
  startRef,
  endRef,
}: AppHeaderProps) {
  // The tab row scrolls when the tasks don't fit; its hidden edge fades in the top bar.
  const [tabRow, setTabRow] = useState<HTMLElement | null>(null);
  const setStart = useCallback(
    (element: HTMLElement | null) => {
      startRef(element);
      setTabRow(element);
    },
    [startRef],
  );
  useEdgeFade(tabRow, wide);
  const languageName = nextLanguage === 'en' ? 'English' : '中文';
  const languagePrefix = t(
    '切换界面语言（Switch interface language）：',
    'Switch interface language: ',
  );
  const pages = PAGES.filter((item) => history || item.page !== 'history');
  const title = pages.find((item) => item.page === page)?.name();

  const overflow: MenuEntry[] = [
    ...(hosts
      ? [
          ...HOSTS.map((kind): MenuEntry => ({
            kind: 'radio',
            id: `app-${kind}`,
            label: HOST_NAMES[kind],
            checked: hosts.current === kind,
            disabled: busy,
            onSelect: () => hosts.onSwitch(kind),
          })),
          { kind: 'separator', id: 'apps-end' } as const,
        ]
      : []),
    ...pages.map(({ page: target, Icon, name }): MenuEntry => ({
      kind: 'item',
      id: `page-${target}`,
      label: name(),
      icon: <Icon size={16} />,
      disabled: busy,
      onSelect: () => onNavigate(target),
    })),
    { kind: 'separator', id: 'pages-end' },
    {
      kind: 'item',
      id: 'language',
      label: languageName,
      lang: nextLanguage,
      accessibleLabel: languagePrefix + languageName,
      icon: <Languages size={16} />,
      disabled: savingLanguage,
      onSelect: onToggleLanguage,
    },
  ];

  return (
    <header
      className="app-header"
      data-layout={wide ? 'wide' : 'pane'}
      // The browser demo also carries the app switcher, so its page buttons turn to icons sooner.
      data-apps={wide && hosts ? '' : undefined}
    >
      <span className="app-header__mark">
        <Mark size={20} />
      </span>
      {wide && hosts && (
        <div
          className="app-header__apps"
          role="group"
          aria-label={t('选择 Office 应用', 'Choose an Office app')}
        >
          {HOSTS.map((kind) => {
            const Icon = HOST_ICONS[kind];
            // Icons with the app's name as tooltip and accessible name, so the task tabs
            // keep the room.
            return (
              <IconButton
                key={kind}
                size="compact"
                label={HOST_NAMES[kind]}
                className={`app-header__app app-header__app--${kind}`}
                aria-pressed={hosts.current === kind}
                disabled={busy}
                onClick={() => hosts.onSwitch(kind)}
                icon={<Icon size={16} />}
              />
            );
          })}
        </div>
      )}
      {page === 'work' ? (
        <>
          <div ref={setStart} className="app-header__start" />
          <div ref={endRef} className="app-header__end" />
        </>
      ) : (
        <div className="app-header__page">
          <IconButton
            size="compact"
            label={t('返回工作台', 'Back to workbench')}
            icon={<ArrowLeft size={20} />}
            disabled={busy}
            onClick={() => onNavigate('work')}
          />
          <span className="app-header__title">{title}</span>
        </div>
      )}
      {wide ? (
        <nav className="app-header__pages" aria-label={t('页面', 'Pages')}>
          {pages.map(({ page: target, Icon, short, name }) => (
            <Button
              key={target}
              variant="subtle"
              size="compact"
              aria-label={name()}
              title={name()}
              aria-current={page === target ? 'page' : undefined}
              disabled={busy}
              onClick={() => onNavigate(target)}
              icon={<Icon size={16} />}
            >
              <span className="app-header__page-label">{short()}</span>
            </Button>
          ))}
          <Button
            variant="subtle"
            size="compact"
            className="app-header__language"
            disabled={savingLanguage}
            title={languagePrefix + languageName}
            onClick={onToggleLanguage}
            icon={<Languages size={16} />}
          >
            <span className="visually-hidden">{languagePrefix}</span>
            <span lang={nextLanguage}>{languageName}</span>
          </Button>
        </nav>
      ) : (
        <MenuButton
          className="app-header__more"
          label={<MoreHorizontal size={20} />}
          accessibleLabel={t('更多选项', 'More options')}
          title={t('更多选项', 'More options')}
          align="end"
          entries={overflow}
        />
      )}
    </header>
  );
}
