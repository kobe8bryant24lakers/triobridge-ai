import { useEffect, useMemo, useRef, useState } from 'react';
import { getUiLanguage, t, useUiLanguage } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { TRANSLATION_LANGUAGES, chooseTask, targetLanguage } from '../../core/intent';
import { complete } from '../../core/model-client';
import { customFormatSuffix } from '../../core/model-presets';
import { parseFormula } from '../../core/output';
import type { ProfileState } from '../../core/profile-store';
import {
  dropInvalidTableExtras,
  dropReportSources,
  parseReport,
  parseTable,
} from '../../core/structured-output';
import {
  HOST_NAMES,
  MAX_INSTRUCTION_LENGTH,
  MAX_RESULT_LENGTH,
  MAX_SOURCE_LENGTH,
  assistantTasks,
  buildMessages,
} from '../../core/tasks';
import type {
  FormulaTarget,
  HostBridge,
  ReportContent,
  SelectionSnapshot,
  TableContent,
} from '../../core/types';
import { EMPTY_RANGE, NO_SELECTION, officeError } from '../../office/bridge';
import { getComplexSamples, type DemoScenario } from '../../office/complex-samples';
import { demoComplete } from '../../office/demo';
import type { MaterialContext } from '../../presentation/types';
import { HeaderPortal, type HeaderSlots } from '../../shell/header-slots';
import { ModelMenu } from '../../shell/ModelMenu';
import { AutoGrowTextarea } from '../../ui/AutoGrowTextarea';
import { Button, IconButton } from '../../ui/Button';
import { ChatAdd, FileText, ShieldCheck, X } from '../../ui/icons';
import type { MenuEntry } from '../../ui/MenuButton';
import { MessageBar } from '../../ui/MessageBar';
import { Composer, type ActionChoice } from './Composer';
import { ResultCard } from './ResultCard';
import { formulaSource, resultCount, resultTitle, taskPlaceholder } from './result-meta';
import {
  contextLabel,
  isEmptySelection,
  pastedLabel,
  targetLabel,
  taskTag,
  type FrozenRun,
  type Run,
  type SentContext,
} from './run';
import { RunMessages } from './RunMessages';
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
const NO_FILES: MaterialContext = { materials: [], includeImages: false };
/** Pasted text shows its length from here on, as it nears the limit. */
const PASTE_COUNT_FROM = MAX_SOURCE_LENGTH - 5_000;

/** The name a translation request gives its target, in the interface language. */
function languageName(id: string) {
  return (
    TRANSLATION_LANGUAGES.find(([code]) => code === id)?.[getUiLanguage() === 'en' ? 1 : 0] ?? id
  );
}

// Focus has nowhere useful to be: it fell to the page or sits on a disabled or removed control.
function focusIsLost() {
  const current = document.activeElement as (HTMLElement & { disabled?: boolean }) | null;
  return !current || current === document.body || !current.isConnected || Boolean(current.disabled);
}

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
  const [pasteOpen, setPasteOpen] = useState(false);
  const [pasted, setPasted] = useState('');
  const [busy, setBusy] = useState<'' | 'reading' | 'generating'>('');
  // The thread: finished runs, then the live one, whose result is the card under it.
  const [frozen, setFrozen] = useState<FrozenRun[]>([]);
  const [live, setLive] = useState<Run>();
  const [result, setResult] = useState('');
  const [resultModel, setResultModel] = useState<{ label: string } | 'demo'>();
  const [generationError, setGenerationError] = useState<{ text: string; stopped: boolean }>();
  // Counts finished generations; each one brings the new result into view.
  const [revealed, setRevealed] = useState(0);
  const input = useRef<HTMLTextAreaElement>(null);
  const pasteInput = useRef<HTMLTextAreaElement>(null);
  const card = useRef<HTMLElement>(null);
  // The live run's selection, released when the run is frozen or the pane goes away.
  const snapshot = useRef<SelectionSnapshot | undefined>(undefined);
  const request = useRef<AbortController | null>(null);
  // Held from Send until the result arrives, so a second Enter or starter can't send twice.
  const operation = useRef(false);
  const disposed = useRef(false);
  const ids = useRef(0);
  const active = Boolean(busy) || switchingModel;
  const hasResult = Boolean(resultModel);
  const task = live?.task;

  const actions: ActionChoice[] = [
    { id: 'auto', label: t('自动', 'Auto') },
    ...tasks.map(({ id, label }) => ({ id, label })),
  ];
  const action = actions.find((choice) => choice.id === actionId) ?? actions[0];
  const pinnedTask = tasks.find((item) => item.id === action.id);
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
  const pasteTooLong = pasted.length > MAX_SOURCE_LENGTH;
  // Auto needs words to choose a task; a pinned task runs without them unless it needs them.
  const canSend =
    !busy &&
    !pasteTooLong &&
    (Boolean(text.trim()) || Boolean(pinnedTask && !pinnedTask.needsInstruction));

  const { report, table, formatError } = useMemo((): {
    report?: ReportContent;
    table?: TableContent;
    formatError: string;
  } => {
    if (!hasResult || !task) return { formatError: '' };
    if (!result.trim())
      return {
        formatError: t('结果为空，请重试。', 'The result is empty. Try again.'),
      };
    if (task.output !== 'text' && result.length > MAX_RESULT_LENGTH)
      return {
        formatError: t(
          '结果超过 100,000 字符。内容已保留，请缩短后再写入。',
          'The result exceeds 100,000 characters. Your content is intact. Shorten it before writing.',
        ),
      };
    try {
      if (task.output === 'document') return { report: parseReport(result), formatError: '' };
      if (task.output === 'table') return { table: parseTable(result), formatError: '' };
      if (task.output === 'formula') parseFormula(result);
      return { formatError: '' };
    } catch (error) {
      return { formatError: officeError(error) };
    }
    // uiLanguage: parser messages follow the interface language.
  }, [result, task, hasResult, uiLanguage]);

  useEffect(() => {
    onBusyChange(active);
    return () => onBusyChange(false);
  }, [active, onBusyChange]);
  useEffect(() => {
    setModelId(profiles.activeId || (bridge.mode === 'demo' ? DEMO_MODEL : ''));
  }, [profiles.activeId, bridge.mode]);
  useEffect(() => {
    disposed.current = false;
    return () => {
      disposed.current = true;
      request.current?.abort();
      void snapshot.current?.dispose?.().catch(() => {});
      snapshot.current = undefined;
    };
  }, []);
  // A new result scrolls into view above the box; focus moves to it only if it was lost.
  useEffect(() => {
    if (!revealed) return;
    const panel = card.current;
    panel?.scrollIntoView?.({ block: 'nearest' });
    if (focusIsLost()) panel?.focus({ preventScroll: true });
  }, [revealed]);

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

  function checkModel() {
    if (!model && !isDemoModel)
      throw new Error(t('请先添加并选择一个模型配置。', 'Add and select a model first.'));
    if (!isDemoModel && sharedUnavailable)
      throw new Error(
        t(
          '请在模型设置中重新读取共享配置后再生成。',
          'Reload the shared configuration in Model Settings before generating.',
        ),
      );
  }

  /** Moves the live run into the finished ones and lets go of its selection. */
  function freezeLive(outcome: FrozenRun['outcome']) {
    if (!live) return;
    const finished: FrozenRun = {
      id: live.id,
      messages: live.messages,
      title: resultTitle(live.task, host),
      outcome,
      text: result,
      output: live.task.output,
      result: hasResult ? result : '',
    };
    setFrozen((list) => [...list, finished]);
    void snapshot.current?.dispose?.().catch(() => {});
    snapshot.current = undefined;
  }

  /** Reads what the request works on: the formula's target, pasted text, or the selection. */
  async function send(pinned?: { taskId?: string; language?: string }) {
    if (operation.current || !ready || switchingModel) return;
    const words = text.trim();
    const chosen = tasks.find((item) => item.id === (pinned?.taskId ?? actionId));
    if (!chosen && !words) return;
    if (chosen?.needsInstruction && !words) return;
    if (text.length > MAX_INSTRUCTION_LENGTH || pasteTooLong) return;
    operation.current = true;
    setBusy('reading');
    setNotice(undefined);
    let generating: Run | undefined;
    try {
      const paste = pasted.trim() ? pasted : '';
      // Excel's rules read only the words, so its task is known before reading.
      let runTask =
        chosen ??
        (host === 'excel'
          ? tasks.find(
              (item) =>
                item.id === chooseTask('excel', words, { selection: false, files: false }).taskId,
            )
          : undefined);
      let language = pinned?.language;
      let source = '';
      let context: SentContext | undefined;
      let readError: string | undefined;
      let empty = '';
      let next: SelectionSnapshot | undefined;
      let target: FormulaTarget | undefined;
      if (paste) {
        source = paste;
        context = { label: pastedLabel(paste), text: paste };
      }
      if (runTask?.output === 'formula' && bridge.formulaTarget) {
        try {
          target = await bridge.formulaTarget();
          if (disposed.current) return;
          source = formulaSource(target, paste);
          context = { label: targetLabel(target), text: source };
        } catch (error) {
          if (disposed.current) return;
          readError = officeError(error);
        }
      } else if (!paste) {
        try {
          const read = await bridge.readSelection();
          if (disposed.current) {
            void read.dispose?.().catch(() => {});
            return;
          }
          if (read.text.trim()) {
            next = read;
            source = read.text;
            context = {
              label: contextLabel(read, bridge.host),
              text: read.text,
              warning: read.warning,
            };
          } else {
            void read.dispose?.().catch(() => {});
            empty = host === 'excel' ? EMPTY_RANGE : NO_SELECTION;
          }
        } catch (error) {
          if (disposed.current) return;
          if (isEmptySelection(error)) empty = officeError(error);
          else readError = officeError(error);
        }
      }
      // Word's rules look at what was read.
      if (!runTask) {
        const choice = chooseTask('word', words, {
          selection: Boolean(source),
          files: false,
          source,
        });
        runTask = tasks.find((item) => item.id === choice.taskId)!;
        language = choice.language;
      }
      // A formula needs its target; a task that needs a source can't run without one.
      const blocked =
        (runTask.output === 'formula' && Boolean(bridge.formulaTarget) && !target) ||
        (runTask.needsSource && !source.trim());
      const error = readError ?? (blocked ? empty : undefined);
      const id = ++ids.current;
      const runLanguage =
        runTask.id === 'translate' ? (language ?? targetLanguage(words, source)) : '';
      const run: Run = {
        id,
        task: runTask,
        language: runLanguage,
        instruction: words,
        source,
        snapshot: next,
        formulaTarget: target,
        files: NO_FILES,
        messages: [
          {
            id,
            kind: 'request',
            text: words,
            tag: taskTag(runTask, runLanguage),
            context,
            error: error || undefined,
          },
        ],
      };
      freezeLive('unused');
      snapshot.current = next;
      setLive(run);
      setResult('');
      setResultModel(undefined);
      setGenerationError(undefined);
      setText('');
      setActionId('auto');
      if (!blocked) generating = run;
    } finally {
      if (!disposed.current) setBusy('');
      if (!generating) operation.current = false;
    }
    if (generating) {
      try {
        await generate(generating);
      } finally {
        operation.current = false;
      }
    }
  }

  /** Asks the model for a run's result; the caller holds `operation`. */
  async function generate(run: Run) {
    setGenerationError(undefined);
    const controller = new AbortController();
    request.current = controller;
    let succeeded = false;
    try {
      const messages = buildMessages(
        run.task,
        run.source,
        run.instruction,
        languageName(run.language),
      );
      checkModel();
      setBusy('generating');
      // Send turned into Stop; keep keyboard focus in the box.
      requestAnimationFrame(() => {
        if (request.current === controller && focusIsLost()) input.current?.focus();
      });
      const reply = isDemoModel
        ? await demoComplete(
            run.task,
            run.source,
            run.instruction,
            controller.signal,
            demoScenario,
            bridge.host,
          )
        : await complete(model!, messages, controller.signal);
      if (controller.signal.aborted || disposed.current) return;
      // A model's table keeps its rows when a total or dropdown it proposed doesn't fit them.
      const output =
        run.task.output === 'table'
          ? dropInvalidTableExtras(reply)
          : run.task.output === 'document'
            ? dropReportSources(reply)
            : reply;
      setResult(output);
      setResultModel(isDemoModel ? 'demo' : { label: `${model!.name} / ${model!.model}` });
      setRevealed((count) => count + 1);
      succeeded = true;
    } catch (error) {
      if (!disposed.current)
        setGenerationError({ text: officeError(error), stopped: controller.signal.aborted });
    } finally {
      if (request.current === controller) request.current = null;
      if (!disposed.current) {
        setBusy('');
        if (!succeeded)
          requestAnimationFrame(() => {
            if (focusIsLost()) input.current?.focus();
          });
      }
    }
  }

  async function retry() {
    if (operation.current || !live) return;
    operation.current = true;
    try {
      await generate(live);
    } finally {
      operation.current = false;
    }
  }

  function start({ taskId, send: now, language }: Start) {
    if (now) {
      void send({ taskId, language });
      return;
    }
    setActionId(taskId);
    input.current?.focus();
  }

  function newConversation() {
    if (operation.current) return;
    void snapshot.current?.dispose?.().catch(() => {});
    snapshot.current = undefined;
    setFrozen([]);
    setLive(undefined);
    setResult('');
    setResultModel(undefined);
    setGenerationError(undefined);
    setActionId('auto');
    input.current?.focus();
  }

  const conversation = frozen.length > 0 || Boolean(live);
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
      {conversation && (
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
  const plusEntries: MenuEntry[] = [
    {
      kind: 'item',
      id: 'paste',
      label: t('粘贴文字', 'Paste text'),
      icon: <FileText size={16} />,
      onSelect: () => {
        setPasteOpen(true);
        requestAnimationFrame(() => pasteInput.current?.focus());
      },
    },
  ];
  const pastePanel = pasteOpen && (
    <div className="assistant-panel">
      <div className="assistant-panel-header">
        <label htmlFor="assistant-paste">{t('参考内容', 'Source text')}</label>
        <IconButton
          size="compact"
          label={t('移除粘贴的文字', 'Remove pasted text')}
          icon={<X size={16} />}
          disabled={active}
          onClick={() => {
            setPasted('');
            setPasteOpen(false);
            input.current?.focus();
          }}
        />
      </div>
      <AutoGrowTextarea
        id="assistant-paste"
        ref={pasteInput}
        className="assistant-paste"
        minRows={3}
        maxRows={8}
        value={pasted}
        placeholder={t(
          '粘贴要处理的文字；有内容时不读取选区。',
          'Paste text to work on. While it has text, the selection is not read.',
        )}
        aria-invalid={pasteTooLong}
        onChange={(event) => setPasted(event.target.value)}
      />
      {pasteTooLong ? (
        <p className="field-error" role="alert">
          {t(
            `参考内容超出 ${(pasted.length - MAX_SOURCE_LENGTH).toLocaleString()} 字符。内容已完整保留，请分段处理（每次最多 30,000 字符）。`,
            `The source is ${(pasted.length - MAX_SOURCE_LENGTH).toLocaleString()} characters over the limit. Your text is intact. Split it into sections of up to 30,000 characters.`,
          )}
        </p>
      ) : (
        pasted.length >= PASTE_COUNT_FROM && (
          <p className="field-help assistant-count">
            {`${pasted.length.toLocaleString()} / ${MAX_SOURCE_LENGTH.toLocaleString()}`}
          </p>
        )
      )}
    </div>
  );
  const showCard =
    Boolean(live) && (busy === 'generating' || hasResult || Boolean(generationError));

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
        {conversation ? (
          <div
            className="assistant-thread"
            role="log"
            aria-live="polite"
            aria-label={t('对话记录', 'Conversation')}
          >
            {frozen.map((run) => (
              <div key={run.id} className="assistant-run assistant-run--frozen">
                <RunMessages messages={run.messages} />
              </div>
            ))}
            {live && (
              <div className="assistant-run">
                <RunMessages messages={live.messages} />
                {showCard && task && (
                  <ResultCard
                    panelRef={card}
                    task={task}
                    host={bridge.host}
                    text={result}
                    report={report}
                    table={table}
                    formulaTarget={live.formulaTarget}
                    hasResult={hasResult}
                    title={resultTitle(task, host)}
                    count={resultCount(task, { report, table }, result)}
                    status={
                      formatError
                        ? { text: t('待修正', 'Needs correction'), tone: 'warning' }
                        : undefined
                    }
                    provenance={
                      resultModel === 'demo'
                        ? t('固定演示样例 · 未调用 AI', 'Fixed demo result · No AI call')
                        : resultModel?.label
                    }
                    generating={
                      busy === 'generating'
                        ? `${t('正在生成…', 'Generating…')} · ${isDemoModel ? t('演示模型', 'Demo model') : (model?.name ?? '')}`
                        : undefined
                    }
                    error={
                      generationError && {
                        text: uiMessage(generationError.text),
                        stopped: generationError.stopped,
                        retryDisabled: active || !ready,
                        onRetry: () => void retry(),
                      }
                    }
                    checks={
                      formatError
                        ? [
                            <MessageBar key="format" intent="warning">
                              {uiMessage(formatError)}
                            </MessageBar>,
                          ]
                        : []
                    }
                  />
                )}
              </div>
            )}
          </div>
        ) : ready ? (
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
        )}
        <Composer
          value={text}
          onChange={setText}
          action={action}
          actions={actions}
          onAction={setActionId}
          onSend={() => void send()}
          onStop={() => request.current?.abort()}
          generating={busy === 'generating'}
          disabled={!ready || switchingModel}
          canSend={canSend}
          placeholder={placeholder}
          plusEntries={plusEntries}
          panels={pastePanel}
          inputRef={input}
          pinned={conversation}
        />
      </section>
    </>
  );
}
