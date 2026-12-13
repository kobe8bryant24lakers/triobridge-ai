import { useEffect, useRef, useState } from 'react';
import { t, useUiLanguage } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { customFormatSuffix } from '../../core/model-presets';
import type { ProfileState } from '../../core/profile-store';
import { HOST_NAMES, assistantTasks } from '../../core/tasks';
import type { HostBridge } from '../../core/types';
import { officeError } from '../../office/bridge';
import { getComplexSamples, type DemoScenario } from '../../office/complex-samples';
import { HeaderPortal, type HeaderSlots } from '../../shell/header-slots';
import { ModelMenu } from '../../shell/ModelMenu';
import { Button, IconButton } from '../../ui/Button';
import { ChatAdd, ShieldCheck } from '../../ui/icons';
import { MessageBar } from '../../ui/MessageBar';
import { Composer, type ActionChoice } from './Composer';
import { taskPlaceholder } from './result-meta';
import { Starters, type Start } from './Starters';

export interface AssistantProps {
  bridge: HostBridge;
  profiles: ProfileState;
  onChooseModel: (id: string) => void | Promise<void>;
  onSettings: () => void;
  onBusyChange: (busy: boolean) => void;
  demoScenario?: DemoScenario;
  onDemoScenarioChange?: (scenario: DemoScenario) => void;
  /** The app header's slots; undefined renders the controls inline, null hides them. */
  header?: HeaderSlots | null;
}

const DEMO_MODEL = '__demo__';

/**
 * Word and Excel's pane: one request box with starters, the conversation above it, and the
 * model in the header. Nothing is read before Send, and nothing is written without a click.
 */
export function Assistant({
  bridge,
  profiles,
  onChooseModel,
  onSettings,
  onBusyChange,
  demoScenario = 'basic',
  onDemoScenarioChange,
  header,
}: AssistantProps) {
  const host = bridge.host === 'excel' ? 'excel' : 'word';
  const uiLanguage = useUiLanguage();
  const tasks = assistantTasks(host);
  const [modelId, setModelId] = useState(
    profiles.activeId || (bridge.mode === 'demo' ? DEMO_MODEL : ''),
  );
  const model = profiles.profiles.find((profile) => profile.id === modelId);
  const isDemoModel = bridge.mode === 'demo' && modelId === DEMO_MODEL;
  const sharedUnavailable =
    profiles.mode === 'checking' || (profiles.mode === 'shared' && profiles.connection !== 'ready');
  const ready = isDemoModel || (Boolean(model) && !sharedUnavailable);
  const [switchingModel, setSwitchingModel] = useState(false);
  const [notice, setNotice] = useState<{ text: string; error?: boolean }>();
  const [text, setText] = useState('');
  // What the next Send runs: Auto, or a task pinned by a starter or the action menu.
  const [actionId, setActionId] = useState('auto');
  const [thread, setThread] = useState<unknown[]>([]);
  const input = useRef<HTMLTextAreaElement>(null);
  const active = switchingModel;

  const actions: ActionChoice[] = [
    { id: 'auto', label: t('自动', 'Auto') },
    ...tasks.map(({ id, label }) => ({ id, label })),
  ];
  const action = actions.find((choice) => choice.id === actionId) ?? actions[0];
  const pinnedTask = tasks.find((task) => task.id === action.id);
  const placeholder =
    action.id === 'auto'
      ? host === 'excel'
        ? t(
            '选中数据后提问，例如：哪个区域增长最快？',
            'Select data and ask, e.g. which region grew fastest?',
          )
        : t(
            '选中内容后输入要求，例如：更正式一些',
            'Select something, then say what you want, e.g. make it more formal',
          )
      : action.id === 'refine'
        ? t('要怎么改？例如：再短一点', 'How should it change? For example: shorter')
        : taskPlaceholder(action.id, host);
  // Auto needs words to choose a task; a pinned task runs without them unless it needs them.
  const canSend = Boolean(text.trim()) || Boolean(pinnedTask && !pinnedTask.needsInstruction);

  useEffect(() => {
    onBusyChange(active);
    return () => onBusyChange(false);
  }, [active, onBusyChange]);
  useEffect(() => {
    setModelId(profiles.activeId || (bridge.mode === 'demo' ? DEMO_MODEL : ''));
  }, [profiles.activeId, bridge.mode]);

  async function chooseModel(id: string) {
    if (switchingModel) return;
    setSwitchingModel(true);
    try {
      if (id !== DEMO_MODEL) await onChooseModel(id);
      // Shared activation is authoritative in the revisioned catalog. A newer
      // activation from another host may already have arrived while awaiting.
      if (profiles.mode !== 'shared' || id === DEMO_MODEL) setModelId(id);
      setNotice(undefined);
    } catch (error) {
      setNotice({ text: officeError(error), error: true });
    } finally {
      setSwitchingModel(false);
    }
  }

  function send(pinned?: { taskId?: string; language?: string }) {
    void pinned;
  }

  function start({ taskId, send: now, language }: Start) {
    if (now) {
      send({ taskId, language });
      return;
    }
    setActionId(taskId);
    input.current?.focus();
  }

  function newConversation() {
    setThread([]);
    setActionId('auto');
    input.current?.focus();
  }

  const models = [
    ...(bridge.mode === 'demo'
      ? [
          {
            id: DEMO_MODEL,
            label: t('演示模型 · 无需 API Key', 'Demo model · No API key required'),
            short: t('演示模型', 'Demo model'),
          },
        ]
      : []),
    ...profiles.profiles.map((profile) => ({
      id: profile.id,
      label: `${profile.name} · ${profile.model}${customFormatSuffix(profile)}`,
      short: profile.name,
    })),
  ];
  const headerEnd = (
    <>
      {thread.length > 0 && (
        <IconButton
          size="compact"
          label={t('新对话', 'New conversation')}
          icon={<ChatAdd size={20} />}
          disabled={active}
          onClick={newConversation}
        />
      )}
      <ModelMenu
        models={models}
        modelId={modelId}
        onChooseModel={(id) => void chooseModel(id)}
        onSettings={onSettings}
        disabled={active}
      />
    </>
  );
  const title = <span className="assistant-title">{t('三桥 AI', 'TrioBridge AI')}</span>;

  return (
    <>
      <h1 id="page-title-work" className="sr-only" tabIndex={-1}>
        {HOST_NAMES[bridge.host]}
        {t(' 工作台', ' Workspace')}
      </h1>
      {header === undefined ? (
        <div className="assistant-header-inline">
          {title}
          {headerEnd}
        </div>
      ) : (
        <>
          <HeaderPortal slots={header} slot="start">
            {title}
          </HeaderPortal>
          <HeaderPortal slots={header} slot="end">
            {headerEnd}
          </HeaderPortal>
        </>
      )}
      <section className="assistant" aria-label={t('助手', 'Assistant')}>
        {notice && (
          <MessageBar
            intent={notice.error ? 'error' : 'success'}
            onDismiss={() => setNotice(undefined)}
            className="assistant-notice"
          >
            {uiMessage(notice.text)}
          </MessageBar>
        )}
        {bridge.mode === 'demo' && (
          <p className="demo-note">
            <ShieldCheck size={16} />
            {isDemoModel
              ? t(
                  '演示模式：使用示例内容和固定结果，不调用模型，也不修改 Office 文件。',
                  'Demo mode: sample content and fixed results. No model is called and no Office file changes.',
                )
              : t(
                  '当前文档为模拟文档；生成时会实际调用选中的模型服务。',
                  'This document is simulated. Generating will call the selected model service.',
                )}
          </p>
        )}
        {bridge.mode === 'demo' && onDemoScenarioChange && (
          <div className="demo-scenario">
            <label>
              {t('示例文档', 'Sample document')}
              <select
                disabled={active}
                value={demoScenario}
                onChange={(event) => onDemoScenarioChange(event.target.value as DemoScenario)}
              >
                <option value="basic">{t('基础示例', 'Basic example')}</option>
                <option value="complex">{t('复杂文档示例', 'Complex example')}</option>
              </select>
            </label>
            <p className="field-help">
              {demoScenario === 'complex'
                ? getComplexSamples().descriptions[bridge.host]
                : t(
                    '使用简短内容熟悉读取、预览和写入。',
                    'Practice reading, previewing, and writing with a short example.',
                  )}{' '}
              {t(
                '切换示例会重置当前演示工作稿。',
                'Switching examples resets the current demo draft.',
              )}
            </p>
          </div>
        )}
        {thread.length === 0 &&
          (ready ? (
            <Starters host={host} language={uiLanguage} onStart={start} disabled={active} />
          ) : (
            <div className="assistant-connect">
              <p>
                {profiles.mode === 'checking'
                  ? t('正在读取共享模型设置…', 'Loading shared model settings…')
                  : sharedUnavailable
                    ? t(
                        '本机模型服务未就绪，请在模型设置中检查连接。',
                        'The local model service isn’t ready. Check the connection in Model Settings.',
                      )
                    : t('连接你的模型后即可开始。', 'Connect your model to get started.')}
              </p>
              <Button variant="primary" onClick={onSettings}>
                {sharedUnavailable || profiles.profiles.length
                  ? t('模型设置', 'Model settings')
                  : t('添加模型', 'Add a model')}
              </Button>
            </div>
          ))}
        <Composer
          value={text}
          onChange={setText}
          action={action}
          actions={actions}
          onAction={setActionId}
          onSend={() => send()}
          onStop={() => {}}
          generating={false}
          disabled={!ready || active}
          canSend={canSend}
          placeholder={placeholder}
          plusEntries={[]}
          inputRef={input}
          pinned={thread.length > 0}
        />
      </section>
    </>
  );
}
