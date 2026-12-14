import { useEffect, useMemo, useRef, useState } from 'react';
import { getUiLanguage, t, useUiLanguage } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { wordMarkdownFormat } from '../../../offline/app/word-markdown.mjs';
import {
  appendEditingTurn,
  buildEditingFollowUp,
  type EditingTurn,
} from '../../core/editing-conversation';
import { checkFigures } from '../../core/figures';
import { TRANSLATION_LANGUAGES, chooseTask, targetLanguage } from '../../core/intent';
import { markupOf, mergeMarkup } from '../../core/markup';
import { complete } from '../../core/model-client';
import { customFormatSuffix } from '../../core/model-presets';
import { parseFormula } from '../../core/output';
import type { ProfileState } from '../../core/profile-store';
import {
  applyReportPlan,
  citeReportSources,
  demoReportFromPlan,
  demoReportPlan,
  parseReportPlan,
  reportFromPlanMessages,
  reportMessages,
  reportPlanMessages,
  type ReportPlan as ReportOutline,
} from '../../core/report-plan';
import {
  dropInvalidTableExtras,
  dropReportSources,
  parseReport,
  parseTable,
  reportFigureText,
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
  OutputKind,
  ReportContent,
  SelectionSnapshot,
  TableContent,
  WriteKind,
  WritePlan,
} from '../../core/types';
import { needsConfirmation } from '../../core/write-policy';
import { EMPTY_RANGE, NO_SELECTION, officeError } from '../../office/bridge';
import { getComplexSamples, type DemoScenario } from '../../office/complex-samples';
import { demoComplete } from '../../office/demo';
import type { MaterialContext } from '../../presentation/types';
import { HeaderPortal, type HeaderSlots } from '../../shell/header-slots';
import { ModelMenu } from '../../shell/ModelMenu';
import { AutoGrowTextarea } from '../../ui/AutoGrowTextarea';
import { Button, IconButton } from '../../ui/Button';
import {
  ChatAdd,
  Check,
  FileText,
  FolderOpen,
  ListOrdered,
  Pencil,
  ShieldCheck,
  X,
} from '../../ui/icons';
import type { MenuEntry } from '../../ui/MenuButton';
import { MessageBar } from '../../ui/MessageBar';
import { Segmented } from '../../ui/Segmented';
import { ConfirmWrite } from '../ConfirmWrite';
import { MaterialsPicker, type MaterialLibrary } from '../MaterialsPicker';
import { ReportEditor } from '../ReportEditor';
import { ReportPlan } from '../ReportPlan';
import { TableEditor } from '../TableEditor';
import { chipsFor } from '../workbench/chips';
import { figureNotes } from '../workbench/figure-notes';
import { MarkupView } from '../workbench/MarkupView';
import { Composer, type ActionChoice } from './Composer';
import { ResultCard } from './ResultCard';
import {
  copyText,
  formulaSource,
  resultCount,
  resultText,
  resultTitle,
  taskPlaceholder,
  writeOptions,
} from './result-meta';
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
import { FrozenSummary, RunMessages } from './RunMessages';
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
const NO_LIBRARY: MaterialLibrary = { materials: [], issues: [] };
/** Pasted text shows its length from here on, as it nears the limit. */
const PASTE_COUNT_FROM = MAX_SOURCE_LENGTH - 5_000;
/** Results kept as JSON: downloads save them as .json. */
const structured = (output: OutputKind) =>
  output === 'document' || output === 'table' || output === 'outline';
const NO_REJECTIONS: ReadonlySet<number> = new Set();

/** A refined result replaces the draft only if it is a usable result of the same kind. */
function checkRefined(output: OutputKind, text: string) {
  if (!text.trim()) throw new Error(t('结果为空，请重试。', 'The result is empty. Try again.'));
  if (output !== 'text' && text.length > MAX_RESULT_LENGTH)
    throw new Error(
      t(
        '结果超过 100,000 字符，请缩短后重试。',
        'The result exceeds 100,000 characters. Shorten the request and try again.',
      ),
    );
  if (output === 'document') parseReport(text);
  if (output === 'table') parseTable(text);
  if (output === 'formula') parseFormula(text);
}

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
  // What the next Send runs. 'default' follows the card: 修改结果 while a result is live and
  // unwritten, otherwise 自动. A starter or the action menu pins a choice for one Send.
  const [actionId, setActionId] = useState('default');
  const [pasteOpen, setPasteOpen] = useState(false);
  const [pasted, setPasted] = useState('');
  const [busy, setBusy] = useState<
    '' | 'files' | 'reading' | 'generating' | 'preparing' | 'writing'
  >('');
  // Word's reference files: checked ones go with each report until cleared. The library keeps
  // every file read, checked or not, while the panel is closed.
  const [files, setFiles] = useState<MaterialContext>(NO_FILES);
  const [library, setLibrary] = useState<MaterialLibrary>(NO_LIBRARY);
  const [filesOpen, setFilesOpen] = useState(false);
  const [filesError, setFilesError] = useState('');
  // 先列提纲: the next report Send makes an outline first, shown in the card to edit and build.
  const [outlineFirst, setOutlineFirst] = useState(false);
  const [outline, setOutline] = useState<ReportOutline>();
  const [previousOutline, setPreviousOutline] = useState<ReportOutline>();
  const [outlineOpen, setOutlineOpen] = useState(false);
  const outlineHeading = useRef<HTMLHeadingElement>(null);
  const filesPanel = useRef<HTMLDivElement>(null);
  // The thread: finished runs, then the live one, whose result is the card under it.
  const [frozen, setFrozen] = useState<FrozenRun[]>([]);
  const [live, setLive] = useState<Run>();
  const [result, setResult] = useState('');
  const [resultModel, setResultModel] = useState<{ label: string } | 'demo'>();
  // A failed or stopped request, and what 重试 runs again: the words of a failed refinement,
  // an outline, or a report built from an outline.
  const [generationError, setGenerationError] = useState<{
    text: string;
    stopped: boolean;
    refine?: string;
    outline?: boolean;
    plan?: ReportOutline;
  }>();
  // The live result's turns, for refining: the first request, then each refinement.
  const [editingTurns, setEditingTurns] = useState<EditingTurn[]>([]);
  const [editing, setEditing] = useState(false);
  const [reportDraft, setReportDraft] = useState<ReportContent | null>(null);
  const [tableDraft, setTableDraft] = useState<TableContent | null>(null);
  // A table cell typed but not applied: refining or writing would miss it.
  const [pendingCell, setPendingCell] = useState(false);
  const editOriginal = useRef({ text: '', written: false });
  // Accept/reject choices for a rewrite's changes; a new result starts with all accepted.
  const [decisions, setDecisions] = useState<{ result: string; rejected: ReadonlySet<number> }>({
    result: '',
    rejected: NO_REJECTIONS,
  });
  const [markupView, setMarkupView] = useState<'markup' | 'final'>('markup');
  // Counts finished generations; each one brings the new result into view.
  const [revealed, setRevealed] = useState(0);
  // What became of the live result, for its summary once the run is frozen.
  const [written, setWritten] = useState(false);
  const [copied, setCopied] = useState(false);
  // The card footer's message: what the last write or copy did, or why it failed.
  const [cardNotice, setCardNotice] = useState<{
    intent: 'info' | 'success' | 'warning' | 'error';
    text: () => string;
  }>();
  // A write that asks first: a formula over a filled cell, or 填充到下方….
  const [plan, setPlan] = useState<WritePlan>();
  const [writeKind, setWriteKind] = useState<WriteKind>('replace');
  const [writeValue, setWriteValue] = useState('');
  const [writeChoice, setWriteChoice] = useState<string>();
  const [writeError, setWriteError] = useState('');
  const activePlan = useRef<WritePlan | undefined>(undefined);
  const writeTrigger = useRef<HTMLElement | null>(null);
  const writeMenu = useRef<HTMLButtonElement>(null);
  const input = useRef<HTMLTextAreaElement>(null);
  const pasteInput = useRef<HTMLTextAreaElement>(null);
  const card = useRef<HTMLElement>(null);
  const chipRow = useRef<HTMLDivElement>(null);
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

  const refinable = Boolean(live) && hasResult;
  const actions: ActionChoice[] = [
    { id: 'auto', label: t('自动', 'Auto') },
    ...(refinable ? [{ id: 'refine', label: t('修改结果', 'Refine') }] : []),
    ...tasks.map(({ id, label }) => ({ id, label })),
  ];
  const actionChoice =
    actionId === 'default' ? (refinable && !written ? 'refine' : 'auto') : actionId;
  const action = actions.find((choice) => choice.id === actionChoice) ?? actions[0];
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
  // Auto and Refine need words; a pinned task runs without them unless it needs them.
  const canSend =
    !busy &&
    (action.id === 'refine' ? !pendingCell : !pasteTooLong) &&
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

  // A rewrite reads as tracked changes against what it was made from; formatted results,
  // and diffs with too many edits, show the final version only.
  const source = live?.source ?? '';
  const markupEligible = task?.id === 'rewrite' && hasResult && !editing && Boolean(source.trim());
  const formattedResult = useMemo(
    () => markupEligible && wordMarkdownFormat(result) !== null,
    [markupEligible, result],
  );
  const markup = useMemo(
    () => (markupEligible && !formattedResult ? markupOf(source, result) : undefined),
    [markupEligible, formattedResult, source, result],
  );
  const markupReason = !markupEligible
    ? undefined
    : formattedResult
      ? t('含格式的结果只显示最终稿', 'Formatted results show the final version only')
      : !markup
        ? t('改动太多，无法逐处标注', 'Too many changes to mark up')
        : undefined;
  const rejected = decisions.result === result ? decisions.rejected : NO_REJECTIONS;
  function decide(id: number, accept: boolean) {
    setDecisions((previous) => {
      const next = new Set(previous.result === result ? previous.rejected : NO_REJECTIONS);
      if (accept) next.delete(id);
      else next.add(id);
      return { result, rejected: next };
    });
  }
  // What the person reviewed: the model's result with any rejected changes put back.
  const finalText = markup && rejected.size ? mergeMarkup(markup, rejected) : result;
  const reviewed = task?.output === 'text' ? finalText : result;
  const allRejected = Boolean(
    markup && markup.changes.length > 0 && rejected.size === markup.changes.length,
  );
  const showMarkup = Boolean(markup) && markupView === 'markup';
  // Figures the draft kept, lost or added, checked locally against what it was made from.
  const keepsFigures = task?.id === 'rewrite' || task?.id === 'translate';
  const instruction = live?.instruction ?? '';
  // Only a report carries files: its figures may come from them as well as from the words.
  const sentFiles = live?.files ?? NO_FILES;
  const figureCheck = useMemo(() => {
    if (!hasResult || !task || (task.output !== 'text' && task.output !== 'document'))
      return undefined;
    const reference = [
      instruction,
      ...sentFiles.materials.flatMap((material) => [
        material.text,
        JSON.stringify(material.tables),
      ]),
    ].join('\n');
    return checkFigures({
      // The text as reviewed: a rejected change puts its figures back.
      result: report ? reportFigureText(report) : finalText,
      source,
      reference,
      keep: keepsFigures,
    });
  }, [hasResult, task, report, finalText, source, instruction, sentFiles, keepsFigures]);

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
      void activePlan.current?.dispose?.().catch(() => {});
      activePlan.current = undefined;
    };
  }, []);
  // A new result shows whole between the header and the pinned box, with its write buttons
  // and the refine chips under it; one too tall for that shows from its title, as Chat does.
  // Focus moves to it only if it was lost.
  useEffect(() => {
    if (!revealed) return;
    const panel = card.current;
    if (!panel) return;
    const first = panel.getBoundingClientRect();
    const bottom = Math.max(first.bottom, chipRow.current?.getBoundingClientRect().bottom ?? 0);
    const height = bottom - first.top;
    const top = document.querySelector('.app-header')?.getBoundingClientRect().bottom ?? 0;
    const limit = input.current?.closest('form')?.getBoundingClientRect().top ?? innerHeight;
    if (first.height && !(first.top >= top && bottom <= limit - 12)) {
      if (height > limit - top - 24) panel.scrollIntoView?.({ block: 'start' });
      else window.scrollBy({ top: bottom - limit + 12 });
    }
    if (focusIsLost()) panel.focus({ preventScroll: true });
  }, [revealed]);
  // A notice in the card's footer, such as 已写入 or a failed write, comes up above the box.
  useEffect(() => {
    const footer = cardNotice && card.current?.querySelector('.action-footer');
    if (!footer) return;
    const bottom = footer.getBoundingClientRect().bottom;
    const limit = input.current?.closest('form')?.getBoundingClientRect().top ?? innerHeight;
    if (bottom > limit - 12) window.scrollBy({ top: bottom - limit + 12 });
  }, [cardNotice]);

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

  function releaseSnapshot() {
    void snapshot.current?.dispose?.().catch(() => {});
    snapshot.current = undefined;
  }

  /** Moves the live run into the finished ones and lets go of its selection. */
  function freezeLive(
    outcome: FrozenRun['outcome'] = written ? 'written' : copied ? 'copied' : 'unused',
  ) {
    if (!live) return;
    const task = live.task;
    const finished: FrozenRun = {
      id: live.id,
      messages: live.messages,
      title: () => resultTitle(task, host),
      outcome,
      text: hasResult ? resultText(live.task.output, reviewed) : '',
      output: live.task.output,
      result: hasResult ? result : '',
    };
    setFrozen((list) => [...list, finished]);
    releaseSnapshot();
  }

  function dismissPlan() {
    void activePlan.current?.dispose?.().catch(() => {});
    activePlan.current = undefined;
    setPlan(undefined);
    setWriteError('');
  }

  /** Empties the live card: its result, its review, its errors, and what became of it. */
  function clearResult() {
    setResult('');
    setResultModel(undefined);
    setGenerationError(undefined);
    setWritten(false);
    setCopied(false);
    setCardNotice(undefined);
    setEditingTurns([]);
    setEditing(false);
    setReportDraft(null);
    setTableDraft(null);
    setPendingCell(false);
    setDecisions({ result: '', rejected: NO_REJECTIONS });
    setMarkupView('markup');
    setOutline(undefined);
    setPreviousOutline(undefined);
    setOutlineOpen(false);
    dismissPlan();
  }

  /**
   * Reads what the request works on (the formula's target, pasted text, or the selection),
   * then runs it. `words` replaces the box's text, for 换成….
   */
  async function send(pinned?: { taskId?: string; language?: string; words?: string }) {
    if (operation.current || !ready || switchingModel) return;
    const typed = pinned?.words === undefined;
    const words = (pinned?.words ?? text).trim();
    const choice = pinned?.taskId ?? action.id;
    if (choice === 'refine') {
      await refine(words, typed);
      return;
    }
    const chosen = tasks.find((item) => item.id === choice);
    // 先列提纲 applies to a report pinned in the box.
    const outlining = choice === 'report' && outlineFirst && action.id === 'report';
    if (!chosen && !words) return;
    if (chosen?.needsInstruction && !words) return;
    if ((typed && text.length > MAX_INSTRUCTION_LENGTH) || pasteTooLong) return;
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
        context = { label: () => pastedLabel(paste), text: paste };
      }
      if (runTask?.output === 'formula' && bridge.formulaTarget) {
        try {
          const found = await bridge.formulaTarget();
          if (disposed.current) return;
          target = found;
          source = formulaSource(found, paste);
          context = { label: () => targetLabel(found), text: source };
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
              label: () => contextLabel(read, bridge.host),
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
      // Word's rules look at what was read, and at the files attached.
      if (!runTask) {
        const choice = chooseTask('word', words, {
          selection: Boolean(source),
          files: files.materials.length > 0,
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
      // A report takes the checked files with it; the run keeps them as they were sent.
      const runFiles = runTask.output === 'document' ? files : NO_FILES;
      const sent = runTask;
      const run: Run = {
        id,
        task: runTask,
        language: runLanguage,
        instruction: words,
        source,
        snapshot: next,
        formulaTarget: target,
        files: runFiles,
        messages: [
          {
            id,
            kind: 'request',
            text: words,
            // The task's label in the language it is shown in.
            tag: () =>
              taskTag(
                assistantTasks(host).find((item) => item.id === sent.id) ?? sent,
                runLanguage,
              ),
            context,
            files: runFiles.materials.length || undefined,
            error: error || undefined,
          },
        ],
      };
      freezeLive();
      snapshot.current = next;
      setLive(run);
      clearResult();
      if (typed) setText('');
      setActionId('default');
      setOutlineFirst(false);
      setFilesOpen(false);
      setFilesError('');
      if (!blocked) generating = run;
    } finally {
      if (!disposed.current) setBusy('');
      if (!generating) operation.current = false;
    }
    if (generating) {
      try {
        await (outlining ? makeOutline(generating) : generate(generating));
      } finally {
        operation.current = false;
      }
    }
  }

  /** 修改结果: the draft as reviewed, the earlier turns and the new words. Nothing is read. */
  async function refine(words: string, typed: boolean) {
    if (!live || !hasResult || !words || pendingCell) return;
    operation.current = true;
    try {
      const id = ++ids.current;
      const run: Run = {
        ...live,
        messages: [
          ...live.messages,
          { id, kind: 'refine', text: words, tag: () => t('修改结果', 'Refine') },
        ],
      };
      setLive(run);
      if (typed) setText('');
      setActionId('default');
      setCardNotice(undefined);
      await generate(run, words);
    } finally {
      operation.current = false;
    }
  }

  /**
   * 先列提纲: asks the model for a report outline, shown in the card to edit and build.
   * `previous` is the outline it replaces, for 恢复上一版. The caller holds `operation`.
   */
  async function makeOutline(run: Run, previous?: ReportOutline) {
    setGenerationError(undefined);
    const controller = new AbortController();
    request.current = controller;
    let succeeded = false;
    try {
      // The same checks as a report: words, and a source within its limit.
      buildMessages(run.task, run.source, run.instruction, languageName(run.language));
      const messages = reportPlanMessages(run.files, {
        requirements: run.instruction,
        documentContent: run.source,
      });
      checkModel();
      setBusy('generating');
      requestAnimationFrame(() => {
        if (request.current === controller && focusIsLost()) input.current?.focus();
      });
      const raw = isDemoModel
        ? JSON.stringify(demoReportPlan(run.files))
        : await complete(model!, messages, controller.signal);
      if (controller.signal.aborted || disposed.current) return;
      const next = parseReportPlan(raw, run.files);
      setPreviousOutline(previous);
      setOutline(next);
      setOutlineOpen(true);
      succeeded = true;
      requestAnimationFrame(() => outlineHeading.current?.focus());
    } catch (error) {
      if (!disposed.current)
        setGenerationError({
          text: officeError(error),
          stopped: controller.signal.aborted,
          outline: true,
        });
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

  /**
   * Asks the model for a run's result, or with `refine`, for a revision of the live one, or
   * with `fromPlan`, for a report built from its outline. The caller holds `operation`.
   */
  async function generate(run: Run, refine?: string, fromPlan?: ReportOutline) {
    setGenerationError(undefined);
    const controller = new AbortController();
    request.current = controller;
    let succeeded = false;
    const refining = refine !== undefined;
    try {
      const textMessages = buildMessages(
        run.task,
        run.source,
        run.instruction,
        languageName(run.language),
      );
      // A report with files or an outline goes to the model with its files; refinements
      // build on the files and the words, not the outline.
      const usesFiles =
        run.task.output === 'document' && (run.files.materials.length > 0 || Boolean(fromPlan));
      const reportRequest = { requirements: run.instruction, documentContent: run.source };
      const base = !usesFiles
        ? textMessages
        : fromPlan && !refining
          ? reportFromPlanMessages(run.files, reportRequest, fromPlan)
          : reportMessages(run.files, reportRequest);
      // Refining builds on the draft as reviewed: rejected changes stay rejected, as
      // hand edits stay edited.
      const messages = refining
        ? buildEditingFollowUp(base, editingTurns, finalText, refine)
        : base;
      checkModel();
      setBusy('generating');
      // Send turned into Stop; keep keyboard focus in the box.
      requestAnimationFrame(() => {
        if (request.current === controller && focusIsLost()) input.current?.focus();
      });
      // The demo model can't revise: it keeps the current preview and says so.
      const reply = isDemoModel
        ? refining
          ? finalText
          : usesFiles
            ? JSON.stringify(
                demoReportFromPlan(fromPlan ?? demoReportPlan(run.files), run.files),
                null,
                2,
              )
            : await demoComplete(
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
      const kept = run.task.output === 'table' ? dropInvalidTableExtras(reply) : reply;
      // An invalid refinement must not replace a usable draft or enter its history.
      if (refining) checkRefined(run.task.output, kept);
      // A report made with files follows its outline, if any, and cites checked files only;
      // one without files cites nothing.
      let output = kept;
      if (usesFiles && !(isDemoModel && refining)) {
        let built = parseReport(kept);
        if (fromPlan && !refining) built = applyReportPlan(built, fromPlan, run.files);
        output = JSON.stringify(citeReportSources(built, run.files), null, 2);
      } else if (run.task.output === 'document' && !(isDemoModel && refining)) {
        output = dropReportSources(kept);
      }
      setResult(output);
      setResultModel(isDemoModel ? 'demo' : { label: `${model!.name} / ${model!.model}` });
      setEditingTurns(
        refining
          ? appendEditingTurn(editingTurns, finalText, refine, output)
          : [{ instruction: run.instruction || run.task.label, result: output }],
      );
      setWritten(false);
      setEditing(false);
      setReportDraft(null);
      setTableDraft(null);
      // Built: the outline folds under the report.
      setOutlineOpen(false);
      if (isDemoModel && refining)
        setCardNotice({
          intent: 'info',
          text: () =>
            t(
              '演示模型已保留当前预览。连接真实模型后可按多轮要求调整内容。',
              'The demo model keeps the current preview. Connect a real model to refine it across turns.',
            ),
        });
      setRevealed((count) => count + 1);
      succeeded = true;
    } catch (error) {
      if (!disposed.current)
        setGenerationError({
          text: officeError(error),
          stopped: controller.signal.aborted,
          refine,
          plan: fromPlan,
        });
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
    const failed = generationError;
    operation.current = true;
    try {
      if (failed?.outline) await makeOutline(live, outline);
      else await generate(live, failed?.refine, failed?.plan);
    } finally {
      operation.current = false;
    }
  }

  /** 按提纲生成报告: the report, built from the outline as edited, into the same card. */
  async function build() {
    if (operation.current || !live || !outline) return;
    operation.current = true;
    setCardNotice(undefined);
    try {
      await generate(live, undefined, outline);
    } finally {
      operation.current = false;
    }
  }

  /** 重新列提纲: a new outline for the same request; the current one can be restored. */
  async function replan() {
    if (operation.current || !live) return;
    operation.current = true;
    try {
      await makeOutline(live, outline);
    } finally {
      operation.current = false;
    }
  }

  /** Reads reference files for the picker; a read that fails says so in the panel. */
  async function readFiles(_label: string, work: (signal: AbortSignal) => Promise<void>) {
    if (operation.current) return;
    operation.current = true;
    setBusy('files');
    setFilesError('');
    const controller = new AbortController();
    request.current = controller;
    try {
      await work(controller.signal);
    } catch (error) {
      if (!disposed.current && !controller.signal.aborted) setFilesError(officeError(error));
    } finally {
      operation.current = false;
      if (request.current === controller) request.current = null;
      if (!disposed.current) setBusy('');
    }
  }

  function closeFiles() {
    setFilesOpen(false);
    setFilesError('');
  }

  /** Writes the result: at once, or after the dialog for an overwrite or 填充到下方…. */
  async function apply(kind: WriteKind, trigger: HTMLElement, choice?: 'column') {
    if (operation.current || !live) return;
    operation.current = true;
    writeTrigger.current = trigger;
    setBusy('preparing');
    setCardNotice(undefined);
    let direct: WritePlan | undefined;
    try {
      const output = live.task.output;
      const value =
        bridge.host === 'word' && output === 'text'
          ? reviewed
          : kind === 'formula'
            ? parseFormula(reviewed)
            : reviewed.trim();
      if (kind === 'document') parseReport(value);
      if (kind === 'table') parseTable(value);
      if (!value.trim())
        throw new Error(
          t('结果为空，请先生成内容。', 'The result is empty. Generate content first.'),
        );
      if (output !== 'text' && value.length > MAX_RESULT_LENGTH)
        throw new Error(
          t(
            '结果超过 100,000 字符，请缩短后再写入。',
            'The result exceeds 100,000 characters. Shorten it before writing.',
          ),
        );
      // A formula goes to the cell it was generated for; other writes keep their own targets.
      const next = await (kind === 'formula' && live.formulaTarget
        ? bridge.prepareWrite(kind, snapshot.current, value, live.formulaTarget)
        : bridge.prepareWrite(kind, snapshot.current, value));
      if (disposed.current) {
        void next.dispose?.().catch(() => {});
        return;
      }
      if (needsConfirmation(kind, next, choice)) {
        activePlan.current = next;
        setWriteKind(kind);
        setWriteValue(value);
        setWriteChoice(choice);
        setWriteError('');
        setPlan(next);
        return;
      }
      direct = next;
      setBusy('writing');
      const outcome = await (choice ? next.commit(value, choice) : next.commit(value));
      if (!disposed.current) finishWrite(outcome);
    } catch (error) {
      // The card stays live, so the person can read the selection again and retry.
      if (!disposed.current) setCardNotice({ intent: 'error', text: () => officeError(error) });
    } finally {
      void direct?.dispose?.().catch(() => {});
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
  }

  /** 确认写入 in the dialog. A failure stays in the dialog, beside what it was about. */
  async function commit(choice?: string) {
    const current = activePlan.current;
    if (!current || operation.current) return;
    operation.current = true;
    setBusy('writing');
    try {
      const outcome = await (choice
        ? current.commit(writeValue, choice)
        : current.commit(writeValue));
      if (disposed.current) return;
      dismissPlan();
      finishWrite(outcome);
    } catch (error) {
      if (!disposed.current) setWriteError(officeError(error));
    } finally {
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
  }

  /** After a write: the card says so, its write buttons disable, and the selection is let go. */
  function finishWrite(outcome: { warning?: string; done?: string } | void) {
    const output = live?.task.output;
    setWritten(true);
    releaseSnapshot();
    setActionId('default');
    setCardNotice({
      intent: outcome?.warning ? 'warning' : 'success',
      text: () =>
        outcome?.warning ||
        outcome?.done ||
        (bridge.mode === 'demo'
          ? t(
              '已写入模拟文档，可展开下方文档查看。真实 Office 文件未被修改。',
              'Written to the demo document. Expand the document below to review the result. Your Office files have not changed.',
            )
          : output === 'table'
            ? t(
                '已创建新工作表，请在 Excel 中查看表格与公式结果。需要恢复时，可删除本次新建的工作表。',
                'New worksheet created. Check its data and formulas in Excel. To undo the change, delete the new worksheet.',
              )
            : t(
                '已写入 Office。需要恢复时，请使用 Office 撤销。',
                'Written to Office. Use Undo in Office to reverse the change.',
              )),
    });
    // The write button is now disabled: keep focus on the card instead of losing it.
    requestAnimationFrame(() => {
      if (focusIsLost()) card.current?.focus({ preventScroll: true });
    });
  }

  async function copy() {
    if (!live) return;
    try {
      await copyText(resultText(live.task.output, reviewed));
      setCopied(true);
      setCardNotice({ intent: 'success', text: () => t('结果已复制。', 'Result copied.') });
    } catch (error) {
      setCardNotice({ intent: 'error', text: () => officeError(error) });
    }
  }

  function download() {
    if (!live) return;
    const url = URL.createObjectURL(new Blob([reviewed], { type: 'text/plain;charset=utf-8' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = `triobridge-${live.task.id}.${structured(live.task.output) ? 'json' : 'txt'}`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  /** 放弃草稿: the run stays in the thread as a summary, and the box is ready for the next request. */
  function discard() {
    if (operation.current) return;
    freezeLive();
    setLive(undefined);
    clearResult();
    setActionId('default');
    input.current?.focus();
  }

  /** 换成…: the live request's words again, as another task, reading the context afresh. */
  /** 重试 on a request that read nothing: the same request, reading the selection again. */
  function resend() {
    if (!live || operation.current) return;
    void send({
      taskId: live.task.id,
      words: live.instruction,
      language: live.language || undefined,
    });
  }

  function redo(taskId: string) {
    if (!live || operation.current) return;
    const next = tasks.find((item) => item.id === taskId);
    if (!next) return;
    // A task that needs words, for a request that had none: pin it and let the person type.
    if (next.needsInstruction && !live.instruction) {
      setActionId(taskId);
      input.current?.focus();
      return;
    }
    void send({ taskId, words: live.instruction });
  }

  function start({ taskId, send: now, language }: Start) {
    if (now) {
      // The starters give way to the conversation: focus goes to the box, as after Send.
      input.current?.focus();
      void send({ taskId, language });
      return;
    }
    setActionId(taskId);
    input.current?.focus();
  }

  function newConversation() {
    if (operation.current) return;
    releaseSnapshot();
    setFrozen([]);
    setLive(undefined);
    clearResult();
    setActionId('default');
    // A fresh start: reference files would otherwise make every Auto request a report.
    setFiles(NO_FILES);
    setLibrary(NO_LIBRARY);
    closeFiles();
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
    ...(host === 'word'
      ? [
          {
            kind: 'item' as const,
            id: 'files',
            label: t('参考文件…', 'Reference files…'),
            icon: <FolderOpen size={16} />,
            onSelect: () => {
              setFilesOpen(true);
              // Straight to 选择文件, the panel's usual first step.
              requestAnimationFrame(() =>
                filesPanel.current
                  ?.querySelector<HTMLButtonElement>('.button-row button:last-child')
                  ?.focus(),
              );
            },
          },
        ]
      : []),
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
  // Reference files above the box; clearing them closes the panel, as removing pasted text does.
  const filesPanelId = 'assistant-files';
  const referencePanel = host === 'word' && filesOpen && (
    <div ref={filesPanel} id={filesPanelId} className="assistant-panel assistant-files">
      <MaterialsPicker
        purpose="report"
        context={files}
        library={library}
        onLibraryChange={(next) => {
          setLibrary(next);
          if (!next.materials.length && !next.issues.length) {
            closeFiles();
            requestAnimationFrame(() => input.current?.focus());
          }
        }}
        busy={active}
        run={readFiles}
        onChange={setFiles}
      />
      {filesError && (
        <p className="field-error" role="alert">
          {uiMessage(filesError)}
        </p>
      )}
    </div>
  );
  // The files chip: how many go with the next report, and the panel to change them.
  const filesChip = host === 'word' && (filesOpen || files.materials.length > 0) && (
    <button
      type="button"
      className="assistant-chip"
      aria-expanded={filesOpen}
      aria-controls={filesOpen ? filesPanelId : undefined}
      onClick={() => (filesOpen ? closeFiles() : setFilesOpen(true))}
    >
      <FolderOpen size={16} />
      {files.materials.length
        ? t(`参考文件 · ${files.materials.length}`, `Reference files · ${files.materials.length}`)
        : t('参考文件', 'Reference files')}
    </button>
  );
  // 先列提纲, beside a pinned report: the next Send makes an outline first.
  const outlineToggle = action.id === 'report' && (
    <Button
      className="assistant-toggle"
      variant="subtle"
      size="compact"
      icon={<ListOrdered size={16} />}
      aria-pressed={outlineFirst}
      disabled={!ready || switchingModel || busy === 'generating'}
      onClick={() => setOutlineFirst(!outlineFirst)}
    >
      {t('先列提纲', 'Outline first')}
    </Button>
  );
  const outlinePanel = outline && live && (
    <ReportPlan
      plan={outline}
      context={live.files}
      busy={active}
      outdated={false}
      canRestore={Boolean(previousOutline)}
      onChange={setOutline}
      onBuild={() => void build()}
      onReplan={() => void replan()}
      onRestore={() => {
        setOutline(previousOutline);
        setPreviousOutline(undefined);
      }}
      headingRef={outlineHeading}
    />
  );
  const showCard =
    Boolean(live) &&
    (busy === 'generating' || hasResult || Boolean(generationError) || Boolean(outline));
  // After a write the selection is let go: the written card keeps its button's name, and an
  // edit after writing offers what still works without the selection.
  const options =
    live &&
    writeOptions(live.task, bridge, written ? live.snapshot : snapshot.current, live.formulaTarget);
  const chips = task && hasResult ? chipsFor(task.id, bridge.host) : [];
  const resultChecks = [
    ...figureNotes(figureCheck, keepsFigures),
    formatError && (
      <MessageBar key="format" intent="warning">
        {uiMessage(formatError)}
      </MessageBar>
    ),
  ].filter(Boolean);
  const structuredEditing = Boolean(reportDraft || tableDraft);
  function toggleStructuredEditor() {
    if (structuredEditing) {
      setReportDraft(null);
      setTableDraft(null);
    } else {
      setReportDraft(report || null);
      setTableDraft(table || null);
    }
  }
  const editControls = task && (
    <div className="result-edit-controls">
      <Button
        variant="subtle"
        size="compact"
        icon={editing ? <Check size={16} /> : <Pencil size={16} />}
        disabled={active || pendingCell}
        onClick={() => {
          if (!editing) {
            editOriginal.current = { text: result, written };
            setReportDraft(report || null);
            setTableDraft(table || null);
          }
          setEditing(!editing);
        }}
      >
        {editing ? t('完成编辑', 'Done') : t('编辑', 'Edit')}
      </Button>
      {editing && (
        <Button
          variant="subtle"
          size="compact"
          disabled={active}
          onClick={() => {
            setResult(editOriginal.current.text);
            setWritten(editOriginal.current.written);
            setEditing(false);
            setPendingCell(false);
            setReportDraft(null);
            setTableDraft(null);
          }}
        >
          {t('取消本轮编辑', 'Cancel')}
        </Button>
      )}
      {editing && structured(task.output) && (
        <Button
          variant="subtle"
          size="compact"
          disabled={active || pendingCell || (!structuredEditing && !report && !table)}
          onClick={toggleStructuredEditor}
        >
          {structuredEditing ? t('编辑 JSON', 'Edit JSON') : t('可视化编辑', 'Visual editor')}
        </Button>
      )}
    </div>
  );
  // The card's body while editing or showing tracked changes; the preview otherwise.
  const cardContent = !task ? undefined : editing ? (
    task.output === 'document' && reportDraft ? (
      <ReportEditor
        report={reportDraft}
        disabled={active}
        onChange={(next) => {
          setReportDraft(next);
          setResult(JSON.stringify(next, null, 2));
          setWritten(false);
        }}
      />
    ) : task.output === 'table' && tableDraft ? (
      <TableEditor
        table={tableDraft}
        disabled={active}
        onPendingChange={setPendingCell}
        onChange={(next) => {
          setTableDraft(next);
          setResult(JSON.stringify(next, null, 2));
          setWritten(false);
        }}
      />
    ) : (
      <label className="result-edit-label">
        {t('编辑结果', 'Edit result')}
        <textarea
          className="result-editor"
          value={result}
          disabled={active}
          aria-invalid={Boolean(formatError)}
          onChange={(event) => {
            setResult(event.target.value);
            setWritten(false);
          }}
        />
      </label>
    )
  ) : showMarkup && markup ? (
    <MarkupView markup={markup} rejected={rejected} onDecide={decide} />
  ) : undefined;
  const redoEntries: MenuEntry[] = live
    ? tasks
        .filter((item) => item.id !== live.task.id)
        .map((item) => ({
          kind: 'item' as const,
          id: item.id,
          label: t(`换成 ${item.label}`, `Redo as ${item.label}`),
          onSelect: () => redo(item.id),
        }))
    : [];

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
                {run.result && <FrozenSummary run={run} />}
              </div>
            ))}
            {live && (
              <div className="assistant-run">
                <RunMessages
                  messages={live.messages}
                  redo={{ entries: redoEntries, disabled: active }}
                  // Stopped before the model, by what it couldn't read: nothing else re-sends it.
                  retry={
                    !showCard && live.messages[0]?.error
                      ? { onRetry: resend, disabled: active }
                      : undefined
                  }
                />
                {showCard && task && (
                  <ResultCard
                    panelRef={card}
                    task={task}
                    host={bridge.host}
                    text={reviewed}
                    report={report}
                    table={table}
                    formulaTarget={live.formulaTarget}
                    content={cardContent}
                    contentMode={editing ? 'editing' : showMarkup && markup ? 'markup' : undefined}
                    hasResult={hasResult}
                    title={resultTitle(task, host)}
                    count={
                      markup
                        ? markup.changes.length === 0
                          ? t('没有修改', 'No changes')
                          : rejected.size
                            ? t(
                                `接受 ${markup.changes.length - rejected.size} / ${markup.changes.length} 处修改`,
                                `${markup.changes.length - rejected.size} of ${markup.changes.length} changes`,
                              )
                            : t(
                                `${markup.changes.length} 处修改`,
                                markup.changes.length === 1
                                  ? '1 change'
                                  : `${markup.changes.length} changes`,
                              )
                        : resultCount(task, { report, table }, result)
                    }
                    headerExtra={
                      markupEligible && (
                        <div className="markup-switch">
                          <Segmented
                            label={t('视图', 'View')}
                            items={[
                              { id: 'markup', label: t('修订', 'Markup') },
                              { id: 'final', label: t('最终稿', 'Final') },
                            ]}
                            selected={markup ? markupView : 'final'}
                            onSelect={(id) => setMarkupView(id as 'markup' | 'final')}
                            disabled={!markup}
                          />
                          {markupReason && <span className="markup-reason">{markupReason}</span>}
                        </div>
                      )
                    }
                    editControls={editControls}
                    status={
                      written
                        ? { text: t('已写入', 'Written'), tone: 'done' }
                        : formatError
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
                    checks={resultChecks}
                    placeholder={!hasResult && outlinePanel ? outlinePanel : undefined}
                    after={
                      outline && (
                        <details
                          className="report-plan-details"
                          open={outlineOpen}
                          onToggle={(event) => setOutlineOpen(event.currentTarget.open)}
                        >
                          <summary>
                            {t(
                              `报告提纲（${outline.sections.length} 节）`,
                              `Report outline (${outline.sections.length === 1 ? '1 section' : `${outline.sections.length} sections`})`,
                            )}
                          </summary>
                          {outlinePanel}
                        </details>
                      )
                    }
                    actions={
                      options && {
                        options,
                        structured: structured(task.output),
                        writeDisabled:
                          active || pendingCell || written || Boolean(formatError) || allRejected,
                        copyDisabled: active || pendingCell || Boolean(formatError),
                        discardDisabled: active,
                        onWrite: (kind, trigger, choice) => void apply(kind, trigger, choice),
                        onCopy: () => void copy(),
                        onDownload: download,
                        onDiscard: discard,
                        toggleRef: writeMenu,
                        notice: cardNotice && (
                          <MessageBar
                            intent={cardNotice.intent}
                            onDismiss={() => setCardNotice(undefined)}
                          >
                            {uiMessage(cardNotice.text())}
                          </MessageBar>
                        ),
                      }
                    }
                  />
                )}
                {chips.length > 0 && (
                  <div
                    ref={chipRow}
                    className="assistant-chips"
                    role="group"
                    aria-label={t('快速修改', 'Quick refinements')}
                  >
                    {chips.map((chip) => (
                      <Button
                        key={chip.label}
                        variant="secondary"
                        size="compact"
                        disabled={active || !ready || pendingCell}
                        onClick={() => void send({ taskId: 'refine', words: chip.text })}
                      >
                        {chip.label}
                      </Button>
                    ))}
                  </div>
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
          panels={
            (pastePanel || referencePanel) && (
              <>
                {pastePanel}
                {referencePanel}
              </>
            )
          }
          attachments={filesChip}
          extra={outlineToggle}
          inputRef={input}
          pinned={conversation}
        />
      </section>
      {plan && live && (
        <ConfirmWrite
          plan={plan}
          kind={writeKind}
          output={writeValue}
          outputKind={live.task.output}
          wordText={bridge.host === 'word' && live.task.output === 'text'}
          returnFocus={writeTrigger.current}
          busy={busy === 'writing'}
          error={uiMessage(writeError)}
          onCancel={dismissPlan}
          onConfirm={(choice) => void commit(choice)}
          initialChoice={writeChoice}
        />
      )}
    </>
  );
}
