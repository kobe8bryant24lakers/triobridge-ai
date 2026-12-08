import { t, useUiLanguage } from '../i18n';
import { uiMessage } from '../i18n-errors';
import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDownToLine,
  ArrowRight,
  Check,
  CheckCheck,
  Copy,
  FileInput,
  Info,
  Pencil,
  ShieldCheck,
} from '../ui/icons';
import { complete } from '../core/model-client';
import {
  appendEditingTurn,
  buildEditingFollowUp,
  MAX_EDITING_FOLLOW_UP_LENGTH,
  type EditingTurn,
} from '../core/editing-conversation';
import { customFormatSuffix } from '../core/model-presets';
import { outlineToText, parseFormula, parseOutline } from '../core/output';
import {
  HOST_NAMES,
  MAX_INSTRUCTION_LENGTH,
  MAX_SOURCE_LENGTH,
  MAX_RESULT_LENGTH,
  TASKS,
  buildMessages,
} from '../core/tasks';
import type { ProfileState } from '../core/profile-store';
import type {
  FormulaTarget,
  HostBridge,
  ReportContent,
  TableContent,
  SelectionSnapshot,
  SlideContent,
  WriteKind,
  WritePlan,
} from '../core/types';
import { officeError } from '../office/bridge';
import { demoComplete } from '../office/demo';
import { ConfirmWrite } from './ConfirmWrite';
import { WordTextPreview } from './WordTextPreview';
import { OutlineEditor } from './OutlineEditor';
import {
  dropInvalidTableExtras,
  dropReportSources,
  parseReport,
  parseTable,
  reportFigureText,
  reportToText,
  tableToText,
} from '../core/structured-output';
import { ReportPreview, TablePreview } from './StructuredPreview';
import { ReportEditor } from './ReportEditor';
import { TableEditor } from './TableEditor';
import { getComplexSamples, type DemoScenario } from '../office/complex-samples';
import { PresentationWorkspace, type PresentationMode } from './PresentationWorkspace';
import { WorkbenchHeader } from './WorkbenchHeader';
import type { HeaderSlots } from '../shell/header-slots';
import { Segmented } from '../ui/Segmented';
import { SourceRow } from './workbench/SourceRow';
import { GenerateBar, Instructions } from './workbench/Instructions';
import { chipsFor, withChip } from './workbench/chips';
import { ResultPanel } from './workbench/ResultPanel';
import { ActionFooter } from './workbench/ActionFooter';
import type { MenuEntry } from '../ui/MenuButton';
import { MessageBar } from '../ui/MessageBar';
import { MarkupView } from './workbench/MarkupView';
import { markupOf, mergeMarkup } from '../core/markup';
import { wordMarkdownFormat } from '../../offline/app/word-markdown.mjs';
import { checkFigures } from '../core/figures';
import { Button } from '../ui/Button';
import { EditingConversation } from './EditingConversation';
import { MaterialsPicker } from './MaterialsPicker';
import { ReportPlan } from './ReportPlan';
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
} from '../core/report-plan';
import type { MaterialContext } from '../presentation/types';

interface Props {
  bridge: HostBridge;
  profiles: ProfileState;
  onChooseModel: (id: string) => void | Promise<void>;
  onSettings: () => void;
  onBusyChange: (busy: boolean) => void;
  demoScenario?: DemoScenario;
  onDemoScenarioChange?: (scenario: DemoScenario) => void;
  presentationMode?: PresentationMode;
  onPresentationModeChange?: (mode: PresentationMode) => void;
  /** The app header's slots; undefined renders the controls inline, null hides them. */
  header?: HeaderSlots | null;
}

const TRANSLATION_LANGUAGES = [
  ['英语', 'English'],
  ['简体中文', 'Simplified Chinese'],
  ['繁体中文', 'Traditional Chinese'],
  ['日语', 'Japanese'],
  ['韩语', 'Korean'],
  ['法语', 'French'],
  ['德语', 'German'],
  ['西班牙语', 'Spanish'],
] as const;
/** A formula's context: the table around its target, plus any selection that was read. */
function formulaSource(target: FormulaTarget, source: string) {
  if (!source.trim()) return target.context;
  const context = JSON.parse(target.context) as Record<string, unknown>;
  // A read Excel selection is JSON: embed it as data, so its quotes are not escaped again.
  let selection: unknown = source;
  try {
    const parsed: unknown = JSON.parse(source);
    if (parsed && typeof parsed === 'object') selection = parsed;
  } catch {
    // Pasted text stays text.
  }
  const full = JSON.stringify({ ...context, selection });
  if (full.length <= MAX_SOURCE_LENGTH) return full;
  // Too long together: keep where the formula goes, and the selection the user chose.
  const brief = JSON.stringify({
    ...context,
    values: undefined,
    displayValues: undefined,
    selection,
  });
  // Still too long: send the selection as it is, as before targets; the write still goes there.
  return brief.length <= MAX_SOURCE_LENGTH ? brief : source;
}
async function copyText(text: string) {
  if (navigator.clipboard) {
    await navigator.clipboard.writeText(text);
    return;
  }
  const input = document.createElement('textarea');
  input.value = text;
  input.style.position = 'fixed';
  input.style.opacity = '0';
  document.body.append(input);
  input.select();
  try {
    if (!document.execCommand('copy'))
      throw new Error(
        t(
          '复制失败，请选中结果手动复制。',
          "Couldn't copy the result. Select the text and copy it manually.",
        ),
      );
  } finally {
    input.remove();
  }
}

const NO_REJECTIONS: ReadonlySet<number> = new Set();

function presentationModes(): { id: PresentationMode; label: string }[] {
  return [
    { id: 'generate', label: t('素材生成', 'Create from files') },
    { id: 'edit', label: t('编辑现有', 'Edit slides') },
    { id: 'chart', label: t('数据图表', 'Charts') },
    { id: 'text', label: t('文案与大纲', 'Text') },
  ];
}

export function Workbench({
  bridge,
  profiles,
  onChooseModel,
  onSettings,
  onBusyChange,
  demoScenario = 'basic',
  onDemoScenarioChange,
  presentationMode: savedPresentationMode,
  onPresentationModeChange,
  header,
}: Props) {
  const uiLanguage = useUiLanguage();
  const tasks = useMemo(() => TASKS[bridge.host], [bridge.host, uiLanguage]);
  const [localPresentationMode, setLocalPresentationMode] = useState<PresentationMode>('generate');
  const presentationMode = savedPresentationMode ?? localPresentationMode;
  const setPresentationMode = onPresentationModeChange ?? setLocalPresentationMode;
  const [presentationBusy, setPresentationBusy] = useState(false);
  const [taskId, setTaskId] = useState(tasks[0].id);
  const task = tasks.find((item) => item.id === taskId)!;
  const [modelId, setModelId] = useState(
    profiles.activeId || (bridge.mode === 'demo' ? '__demo__' : ''),
  );
  const model = profiles.profiles.find((p) => p.id === modelId);
  const isDemoModel = bridge.mode === 'demo' && modelId === '__demo__';
  const [source, setSource] = useState('');
  const snapshot = useRef<SelectionSnapshot | undefined>(undefined);
  // The cell a formula was generated for, captured when generating; the write goes there.
  const [formulaTarget, setFormulaTarget] = useState<FormulaTarget>();
  const [sourceStatus, setSourceStatus] = useState<'empty' | 'manual' | 'read' | 'written'>(
    'empty',
  );
  const [instruction, setInstruction] = useState('');
  const instructionInput = useRef<HTMLTextAreaElement>(null);
  // The source text shows while it is empty or typed; a read folds it behind 显示原文.
  const [sourceOpen, setSourceOpen] = useState(true);
  const [language, setLanguage] = useState<string>(TRANSLATION_LANGUAGES[0][0]);
  const [result, setResult] = useState('');
  const [editingTurns, setEditingTurns] = useState<EditingTurn[]>([]);
  const [followUp, setFollowUp] = useState('');
  const [resultModel, setResultModel] = useState<{ label: string } | 'demo'>();
  const [editing, setEditing] = useState(false);
  const [slideDraft, setSlideDraft] = useState<SlideContent[] | null>(null);
  const [reportDraft, setReportDraft] = useState<ReportContent | null>(null);
  const [tableDraft, setTableDraft] = useState<TableContent | null>(null);
  const [pendingCell, setPendingCell] = useState(false);
  const editOriginal = useRef({ text: '', written: false });
  const [busy, setBusy] = useState<
    'reading' | 'files' | 'generating' | 'preparing' | 'writing' | ''
  >('');
  // A Word report's source files and its outline (piece 4b).
  const [files, setFiles] = useState<MaterialContext>({ materials: [], includeImages: false });
  const [reportPlan, setReportPlan] = useState<ReportOutline>();
  const [previousReportPlan, setPreviousReportPlan] = useState<ReportOutline>();
  const [reportPlanStamp, setReportPlanStamp] = useState('');
  const [reportPlanOpen, setReportPlanOpen] = useState(false);
  const reportPlanHeading = useRef<HTMLHeadingElement>(null);
  const [switchingModel, setSwitchingModel] = useState(false);
  const [notice, setNotice] = useState<{
    text: string | (() => string);
    error?: boolean;
    warning?: boolean;
  }>();
  const [written, setWritten] = useState(false);
  // The source and instructions a result was generated from, for its markup and figure check.
  const [generatedFrom, setGeneratedFrom] = useState<{ source: string; instruction: string }>();
  // Accept/reject choices for a rewrite's changes; a new result starts with all accepted.
  const [decisions, setDecisions] = useState<{ result: string; rejected: ReadonlySet<number> }>({
    result: '',
    rejected: NO_REJECTIONS,
  });
  const [markupView, setMarkupView] = useState<'markup' | 'final'>('markup');
  // A failed or stopped generation, shown in the result area with 重试.
  const [generationError, setGenerationError] = useState<{
    text: string;
    stopped: boolean;
    retry: 'generate' | 'follow-up' | 'outline';
  }>();
  const [outdated, setOutdated] = useState(false);
  // Counts finished generations; each one brings the new result into view.
  const [revealed, setRevealed] = useState(0);
  const [plan, setPlan] = useState<WritePlan>();
  const [writeKind, setWriteKind] = useState<WriteKind>('replace');
  const [writeValue, setWriteValue] = useState('');
  const [writeError, setWriteError] = useState('');
  const request = useRef<AbortController | null>(null);
  const activePlan = useRef<WritePlan | undefined>(undefined);
  const writeTrigger = useRef<HTMLElement | null>(null);
  const writeMenu = useRef<HTMLButtonElement>(null);
  const outputRef = useRef<HTMLElement>(null);
  const generateButton = useRef<HTMLButtonElement>(null);
  const stopButton = useRef<HTMLButtonElement>(null);
  const disposed = useRef(false);
  const active = Boolean(busy) || Boolean(plan) || switchingModel || presentationBusy;
  const sharedUnavailable =
    profiles.mode === 'checking' || (profiles.mode === 'shared' && profiles.connection !== 'ready');
  const operation = useRef(false);
  const hasResult = Boolean(resultModel);
  const sourceError =
    source.length > MAX_SOURCE_LENGTH
      ? t(
          `参考内容超出 ${(source.length - MAX_SOURCE_LENGTH).toLocaleString()} 字符。内容已完整保留，请分段处理（每次最多 30,000 字符）。`,
          `The source is ${(source.length - MAX_SOURCE_LENGTH).toLocaleString()} characters over the limit. Your text is intact. Split it into sections of up to 30,000 characters.`,
        )
      : '';
  const instructionError =
    instruction.length > MAX_INSTRUCTION_LENGTH
      ? t(
          '要求超过 4,000 字符。内容已保留，请缩短后生成。',
          'Instructions exceed 4,000 characters. Your text is intact. Shorten it before generating.',
        )
      : '';
  // An outline is outdated once what it was made from changes.
  const reportFingerprint = JSON.stringify([
    instruction.trim(),
    source,
    files.materials.map((material) => [material.id, material.name]),
    files.includeImages,
  ]);
  const languageName =
    TRANSLATION_LANGUAGES.find(([id]) => id === language)?.[uiLanguage === 'en' ? 1 : 0] ??
    language;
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

  // Focus has nowhere useful to be: it fell to the page or sits on a disabled or removed control.
  function focusIsLost() {
    const current = document.activeElement as (HTMLElement & { disabled?: boolean }) | null;
    return (
      !current || current === document.body || !current.isConnected || Boolean(current.disabled)
    );
  }
  // The first lasting reason Generate is unavailable, shown next to the button.
  function findGenerateBlocker(): { text: string; settings?: boolean } | undefined {
    if (pendingCell)
      return {
        text: t(
          '先完成或取消正在编辑的单元格。',
          'Finish or cancel the cell you are editing first.',
        ),
      };
    if (!model && !isDemoModel)
      return { text: t('还没有可用的模型。', 'No model is set up yet.'), settings: true };
    if (!isDemoModel && sharedUnavailable)
      return {
        text:
          profiles.mode === 'checking'
            ? t('正在读取共享模型设置…', 'Loading shared model settings…')
            : t(
                '本机模型服务未就绪，请在模型设置中检查连接。',
                'The local model service isn’t ready. Check the connection in Model Settings.',
              ),
      };
    if (task.needsSource && !source.trim())
      return {
        text: bridge.capabilities.read
          ? t(
              '先读取选区，或在上方粘贴参考内容。',
              'Read the selection or paste source text above first.',
            )
          : t('先在上方粘贴参考内容。', 'Paste source text above first.'),
      };
    if (task.needsInstruction && !instruction.trim())
      return { text: t('先填写具体要求。', 'Enter your requirements first.') };
    if (sourceError || instructionError)
      return {
        text: t('内容超出长度上限，请按上方提示缩短。', 'Shorten the text as noted above first.'),
      };
  }
  const generateBlocker = findGenerateBlocker();
  const readName =
    bridge.mode === 'demo'
      ? t('读取示例选区', 'Read sample selection')
      : t('读取选区', 'Read selection');
  const characters = (count: number) =>
    `${count.toLocaleString()}${t(' 字符', count === 1 ? ' character' : ' characters')}`;
  const sourceSummary =
    sourceStatus === 'read' && snapshot.current
      ? `${uiMessage(snapshot.current.label)} · ${characters(source.length)}`
      : sourceStatus === 'written'
        ? t(
            '写入完成 · 再次处理前请重新读取',
            'Write complete · Read the selection again to continue',
          )
        : sourceStatus === 'manual'
          ? `${t('手动输入', 'Typed or pasted')} · ${characters(source.length)}`
          : !task.needsSource
            ? t('可选：读取选区作为参考。', 'Optional: read a selection as reference.')
            : bridge.host === 'excel'
              ? t(
                  `在 Excel 中选中数据，然后点「${readName}」。`,
                  `Select data in Excel, then choose ${readName}.`,
                )
              : bridge.host === 'powerpoint'
                ? t(
                    `在幻灯片中选中文字，然后点「${readName}」，或直接粘贴。`,
                    `Select text on a slide, then choose ${readName}, or paste it here.`,
                  )
                : t(
                    `在 Word 中选中文字，然后点「${readName}」，或直接粘贴。`,
                    `Select text in Word, then choose ${readName}, or paste it here.`,
                  );
  const instructionPlaceholder =
    task.id === 'formula'
      ? t(
          '例如：计算每个区域的毛利率（毛利 ÷ 销售额）',
          "Example: Calculate each region's margin (profit ÷ revenue).",
        )
      : task.id === 'outline'
        ? t(
            '例如：为季度工作回顾生成 5 页演示大纲，面向团队成员',
            "Example: Create a five-slide outline for the team's quarterly review.",
          )
        : task.id === 'ask'
          ? t(
              '例如：哪个区域的季度合计最高？',
              'Example: Which region has the highest quarterly total?',
            )
          : task.id === 'generate'
            ? t(
                '例如：写一封项目进度邮件，包含已完成事项和下周计划',
                "Example: Draft a project update email with completed tasks and next week's plan.",
              )
            : task.id === 'report'
              ? t(
                  '例如：生成项目验收报告，包含指标对比表、风险与行动计划',
                  'Example: Create an acceptance report with a metrics table, risks, and an action plan.',
                )
              : task.id === 'table'
                ? t(
                    '例如：创建项目进度表，包含负责人、计划工时、实际工时和差异公式',
                    'Example: Create a project tracker with an owner, planned hours, actual hours, and a variance formula.',
                  )
                : t(
                    '例如：语气更简洁，保留所有数字与专业术语',
                    'Example: Use a concise tone and keep all numbers and technical terms.',
                  );
  const reportPlanPanel = reportPlan && (
    <ReportPlan
      plan={reportPlan}
      context={files}
      busy={active}
      outdated={reportPlanStamp !== reportFingerprint}
      canRestore={Boolean(previousReportPlan)}
      onChange={setReportPlan}
      onBuild={() => void generate(false, reportPlan)}
      onReplan={() => void makeReportPlan()}
      onRestore={() => {
        setReportPlan(previousReportPlan);
        setPreviousReportPlan(undefined);
      }}
      headingRef={reportPlanHeading}
    />
  );
  const showBlocker = Boolean(generateBlocker && !busy);

  async function chooseModel(id: string) {
    if (switchingModel) return;
    setSwitchingModel(true);
    try {
      if (id !== '__demo__') await onChooseModel(id);
      // Shared activation is authoritative in the revisioned catalog. A newer
      // activation from another host may already have arrived while awaiting.
      if (profiles.mode !== 'shared' || id === '__demo__') setModelId(id);
      setNotice(undefined);
    } catch (error) {
      setNotice({ text: officeError(error), error: true });
    } finally {
      setSwitchingModel(false);
    }
  }

  useEffect(() => {
    onBusyChange(active);
    return () => onBusyChange(false);
  }, [active, onBusyChange]);
  // After the render that shows a new result, focus it and bring it into view. Focus
  // alone leaves a half-visible result where it is, under the pinned footer of a pane.
  useEffect(() => {
    if (!revealed) return;
    const panel = outputRef.current;
    panel?.focus({ preventScroll: true });
    panel?.scrollIntoView?.({ block: 'nearest' });
  }, [revealed]);
  useEffect(() => {
    setModelId(profiles.activeId || (bridge.mode === 'demo' ? '__demo__' : ''));
  }, [profiles.activeId, bridge.mode]);
  useEffect(() => {
    disposed.current = false;
    return () => {
      disposed.current = true;
      request.current?.abort();
      void snapshot.current?.dispose?.().catch(() => {});
      void activePlan.current?.dispose?.().catch(() => {});
    };
  }, []);

  function invalidate(clear = false) {
    setEditingTurns([]);
    setGenerationError(undefined);
    setFollowUp('');
    if (clear) {
      setResult('');
      setResultModel(undefined);
    }
    setOutdated(!clear && hasResult);
    setSlideDraft(null);
    setReportDraft(null);
    setTableDraft(null);
    setPendingCell(false);
    setWritten(false);
    setEditing(false);
    setNotice(undefined);
  }
  function selectTask(id: string) {
    setTaskId(id);
    setFormulaTarget(undefined);
    setReportPlan(undefined);
    setPreviousReportPlan(undefined);
    invalidate(true);
  }
  function releaseSource() {
    void snapshot.current?.dispose?.().catch(() => {});
    snapshot.current = undefined;
  }
  function editSource(value: string) {
    releaseSource();
    setSource(value);
    setSourceStatus(value ? 'manual' : 'empty');
    invalidate();
  }
  async function read() {
    if (operation.current) return;
    operation.current = true;
    setBusy('reading');
    setNotice(undefined);
    try {
      const next = await bridge.readSelection();
      if (disposed.current) {
        void next.dispose?.().catch(() => {});
        return;
      }
      releaseSource();
      snapshot.current = next;
      setSource(next.text);
      setSourceStatus('read');
      setSourceOpen(false);
      invalidate();
    } catch (error) {
      setNotice({ text: officeError(error), error: true });
    } finally {
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
  }
  async function runFiles(_label: string, work: (signal: AbortSignal) => Promise<void>) {
    if (operation.current) return;
    operation.current = true;
    setBusy('files');
    setNotice(undefined);
    const controller = new AbortController();
    request.current = controller;
    try {
      await work(controller.signal);
    } catch (error) {
      if (!disposed.current && !controller.signal.aborted)
        setNotice({ text: officeError(error), error: true });
    } finally {
      operation.current = false;
      request.current = null;
      if (!disposed.current) setBusy('');
    }
  }
  async function makeReportPlan() {
    if (operation.current || active || pendingCell) return;
    operation.current = true;
    setNotice(undefined);
    setGenerationError(undefined);
    try {
      // The same checks as generating: a requirement, and source text within its limit.
      buildMessages(task, source, instruction, languageName);
      const messages = reportPlanMessages(files, {
        requirements: instruction.trim(),
        documentContent: source,
      });
      checkModel();
      const controller = new AbortController();
      request.current = controller;
      setBusy('generating');
      const raw = isDemoModel
        ? JSON.stringify(demoReportPlan(files))
        : await complete(model!, messages, controller.signal);
      if (controller.signal.aborted || disposed.current) return;
      const next = parseReportPlan(raw, files);
      setPreviousReportPlan(reportPlan);
      setReportPlan(next);
      setReportPlanStamp(reportFingerprint);
      setReportPlanOpen(true);
      const count = next.sections.length;
      setNotice({
        text: () =>
          t(
            `已列出 ${count} 节提纲。检查每节的标题、要点和文件，再按提纲生成报告。`,
            `Outlined ${count === 1 ? '1 section' : `${count} sections`}. Check each heading, its points and files, then build the report.`,
          ),
      });
      requestAnimationFrame(() => reportPlanHeading.current?.focus());
    } catch (error) {
      if (!disposed.current)
        setGenerationError({
          text: officeError(error),
          stopped: Boolean(request.current?.signal.aborted),
          retry: 'outline',
        });
    } finally {
      if (!disposed.current) setBusy('');
      operation.current = false;
      request.current = null;
    }
  }
  async function generate(continuing = false, fromPlan?: ReportOutline) {
    if (operation.current || active || pendingCell) return;
    if (continuing && (!hasResult || outdated || editing || !followUp.trim())) return;
    operation.current = true;
    setNotice(undefined);
    setGenerationError(undefined);
    let succeeded = false;
    try {
      // A formula is generated for the selected cell, with the table around it as context. The
      // target is kept only with the result it was generated for.
      let target = task.output === 'formula' ? formulaTarget : undefined;
      if (task.output === 'formula' && bridge.formulaTarget && !continuing) {
        target = await bridge.formulaTarget();
        if (disposed.current) return;
      }
      const textMessages = buildMessages(
        task,
        task.output === 'formula' && target ? formulaSource(target, source) : source,
        instruction,
        languageName,
      );
      // A Word report with files or an outline goes to the model with the files; refinements
      // build on the files and requirement, not the outline.
      const usesFiles =
        task.output === 'document' && (files.materials.length > 0 || Boolean(fromPlan));
      const reportRequest = { requirements: instruction.trim(), documentContent: source };
      const baseMessages = usesFiles
        ? fromPlan && !continuing
          ? reportFromPlanMessages(files, reportRequest, fromPlan)
          : reportMessages(files, reportRequest)
        : textMessages;
      // Refining builds on the draft as reviewed: rejected changes stay rejected, as
      // manual edits stay edited.
      const messages = continuing
        ? buildEditingFollowUp(baseMessages, editingTurns, finalText, followUp)
        : baseMessages;
      checkModel();
      const controller = new AbortController();
      request.current = controller;
      setBusy('generating');
      // The pressed control is disabled while generating; keep keyboard focus on something usable.
      // A fast answer may already have focused the result, so only act while this request runs.
      requestAnimationFrame(() => {
        if (request.current === controller && focusIsLost())
          (continuing ? outputRef : stopButton).current?.focus();
      });
      const reply = isDemoModel
        ? continuing
          ? finalText
          : usesFiles
            ? JSON.stringify(demoReportFromPlan(fromPlan ?? demoReportPlan(files), files), null, 2)
            : await demoComplete(task, source, instruction, controller.signal, demoScenario)
        : await complete(model!, messages, controller.signal);
      if (controller.signal.aborted || disposed.current) return;
      // A model's table keeps its rows when a total or dropdown it proposed doesn't fit them.
      const text = task.output === 'table' ? dropInvalidTableExtras(reply) : reply;
      // An invalid follow-up must not replace a usable draft or enter its history.
      if (continuing) {
        if (!text.trim())
          throw new Error(t('结果为空，请重试。', 'The result is empty. Try again.'));
        if (task.output !== 'text' && text.length > MAX_RESULT_LENGTH)
          throw new Error(
            t(
              '结果超过 100,000 字符，请缩短后重试。',
              'The result exceeds 100,000 characters. Shorten the request and try again.',
            ),
          );
        if (task.output === 'outline') parseOutline(text);
        if (task.output === 'document') parseReport(text);
        if (task.output === 'table') parseTable(text);
        if (task.output === 'formula') parseFormula(text);
      }
      // A report made with files is bound to its outline, if any, and cites checked files only.
      let output = text;
      if (usesFiles && !(isDemoModel && continuing)) {
        let built = parseReport(text);
        if (fromPlan && !continuing) built = applyReportPlan(built, fromPlan, files);
        output = JSON.stringify(citeReportSources(built, files), null, 2);
      } else if (task.output === 'document' && !(isDemoModel && continuing)) {
        output = dropReportSources(text);
      }
      setResult(output);
      setFormulaTarget(target);
      if (!continuing) setGeneratedFrom({ source, instruction: instruction.trim() });
      // Built: the outline folds under the requirement, as the slide plan does.
      setReportPlanOpen(false);
      setEditingTurns(
        continuing
          ? appendEditingTurn(editingTurns, finalText, followUp, output)
          : [{ instruction: instruction.trim() || task.label, result: output }],
      );
      setFollowUp('');
      setOutdated(false);
      setWritten(false);
      setEditing(false);
      setSlideDraft(null);
      setReportDraft(null);
      setTableDraft(null);
      setResultModel(isDemoModel ? 'demo' : { label: `${model!.name} / ${model!.model}` });
      if (isDemoModel && continuing)
        setNotice({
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
          stopped: Boolean(request.current?.signal.aborted),
          retry: continuing ? 'follow-up' : 'generate',
        });
    } finally {
      if (!disposed.current) setBusy('');
      operation.current = false;
      request.current = null;
      if (!succeeded && !disposed.current)
        requestAnimationFrame(() => {
          if (focusIsLost()) (continuing ? outputRef : generateButton).current?.focus();
        });
    }
  }
  async function prepare(kind: WriteKind, trigger: HTMLElement) {
    if (operation.current) return;
    operation.current = true;
    writeTrigger.current = trigger;
    setBusy('preparing');
    setNotice(undefined);
    try {
      const wordText = bridge.host === 'word' && task.output === 'text';
      const reviewed = task.output === 'text' ? finalText : result;
      const text = wordText
        ? reviewed
        : kind === 'formula'
          ? parseFormula(reviewed)
          : reviewed.trim();
      if (kind === 'slides') parseOutline(text);
      if (kind === 'document') parseReport(text);
      if (kind === 'table') parseTable(text);
      if (!text.trim())
        throw new Error(
          t('结果为空，请先生成内容。', 'The result is empty. Generate content first.'),
        );
      if (task.output !== 'text' && text.length > MAX_RESULT_LENGTH)
        throw new Error(
          t(
            '结果超过 100,000 字符，请缩短后再写入。',
            'The result exceeds 100,000 characters. Shorten it before writing.',
          ),
        );
      // A formula goes to the cell it was generated for; other writes keep their own targets.
      const next = await (kind === 'formula' && formulaTarget
        ? bridge.prepareWrite(kind, snapshot.current, text, formulaTarget)
        : bridge.prepareWrite(kind, snapshot.current, text));
      if (disposed.current) {
        void next.dispose?.().catch(() => {});
        return;
      }
      setWriteValue(text);
      setWriteError('');
      activePlan.current = next;
      setWriteKind(kind);
      setPlan(next);
    } catch (error) {
      setNotice({ text: officeError(error), error: true });
    } finally {
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
  }
  function dismissPlan() {
    void activePlan.current?.dispose?.().catch(() => {});
    activePlan.current = undefined;
    setPlan(undefined);
  }
  async function commit(choice?: string) {
    if (!plan || operation.current) return;
    operation.current = true;
    setBusy('writing');
    try {
      const outcome = await (choice ? plan.commit(writeValue, choice) : plan.commit(writeValue));
      setWritten(true);
      dismissPlan();
      releaseSource();
      setSourceStatus('written');
      setNotice({
        warning: Boolean(outcome?.warning),
        text: () =>
          outcome?.warning ||
          outcome?.done ||
          (bridge.mode === 'demo'
            ? t(
                '已写入模拟文档，可展开下方文档查看。真实 Office 文件未被修改。',
                'Written to the demo document. Expand the document below to review the result. Your Office files have not changed.',
              )
            : task.output === 'table'
              ? t(
                  '已创建新工作表，请在 Excel 中查看表格与公式结果。需要恢复时，可删除本次新建的工作表。',
                  'New worksheet created. Check its data and formulas in Excel. To undo the change, delete the new worksheet.',
                )
              : t(
                  '已写入 Office。需要恢复时，请使用 Office 撤销。',
                  'Written to Office. Use Undo in Office to reverse the change.',
                )),
      });
      requestAnimationFrame(() => outputRef.current?.focus());
    } catch (error) {
      setWriteError(
        `${officeError(error)}${task.output === 'outline' ? t(' 如已出现部分新页面，请先检查并撤销，再重试。', ' If any slides have already been added, check and undo those changes before trying again.') : ''}`,
      );
    } finally {
      operation.current = false;
      setBusy('');
    }
  }
  async function copy() {
    try {
      await copyText(
        task.output === 'outline'
          ? outlineToText(result)
          : task.output === 'document'
            ? reportToText(parseReport(result))
            : task.output === 'table'
              ? tableToText(parseTable(result))
              : task.output === 'text'
                ? finalText
                : result,
      );
      setNotice({ text: () => t('结果已复制。', 'Result copied.') });
    } catch (error) {
      setNotice({ text: officeError(error), error: true });
    }
  }
  function download() {
    const url = URL.createObjectURL(
      new Blob([task.output === 'text' ? finalText : result], {
        type: 'text/plain;charset=utf-8',
      }),
    );
    const a = document.createElement('a');
    a.href = url;
    a.download = `triobridge-${task.id}.${['outline', 'document', 'table'].includes(task.output) ? 'json' : 'txt'}`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
  function discard() {
    invalidate(true);
    setGeneratedFrom(undefined);
    setDecisions({ result: '', rejected: NO_REJECTIONS });
    setMarkupView('markup');
    setFormulaTarget(undefined);
    requestAnimationFrame(() => {
      const button = generateButton.current;
      (button && !button.disabled ? button : instructionInput.current)?.focus();
    });
  }
  const { slides, report, table, formatError } = useMemo(() => {
    if (!hasResult) return { formatError: '' };
    if (!result.trim())
      return {
        formatError: t(
          '结果为空，请输入内容后再写入。',
          'The result is empty. Enter content before writing.',
        ),
      };
    if (task.output !== 'text' && result.length > MAX_RESULT_LENGTH)
      return {
        formatError: t(
          '结果超过 100,000 字符。内容已保留，请缩短后再写入。',
          'The result exceeds 100,000 characters. Your content is intact. Shorten it before writing.',
        ),
      };
    try {
      if (task.output === 'outline') return { slides: parseOutline(result), formatError: '' };
      if (task.output === 'document') return { report: parseReport(result), formatError: '' };
      if (task.output === 'table') return { table: parseTable(result), formatError: '' };
      if (task.output === 'formula') parseFormula(result);
      return { formatError: '' };
    } catch (error) {
      return { formatError: officeError(error) };
    }
  }, [result, task.output, hasResult, uiLanguage]);
  const denseSlides = slides?.flatMap((slide, i) =>
    slide.bullets.join('').length > 450 ? [i + 1] : [],
  );
  const canReplace =
    bridge.capabilities.replace && Boolean(snapshot.current?.replace) && task.output === 'text';
  const canInsert = bridge.capabilities.insert && task.output === 'text';
  const canFormula = bridge.capabilities.formula && task.output === 'formula';
  const canSlides = bridge.capabilities.slides && task.output === 'outline';
  const canDocument = bridge.capabilities.document && task.output === 'document';
  const canTable = bridge.capabilities.table && task.output === 'table';
  const structured = ['outline', 'document', 'table'].includes(task.output);
  const structuredEditing = Boolean(slideDraft || reportDraft || tableDraft);
  // A rewrite reads as tracked changes against what it was made from; formatted results,
  // and diffs with too many edits, show the final version only.
  const markupEligible =
    task.id === 'rewrite' && hasResult && !editing && Boolean(generatedFrom?.source.trim());
  const formattedResult = useMemo(
    () => markupEligible && wordMarkdownFormat(result) !== null,
    [markupEligible, result],
  );
  const markup = useMemo(
    () =>
      markupEligible && !formattedResult ? markupOf(generatedFrom!.source, result) : undefined,
    [markupEligible, formattedResult, generatedFrom, result],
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
  const allRejected = Boolean(
    markup && markup.changes.length > 0 && rejected.size === markup.changes.length,
  );
  const showMarkup = Boolean(markup) && markupView === 'markup';
  const writeBlocked =
    active || pendingCell || outdated || written || Boolean(formatError) || allRejected;
  // PowerPoint's other modes hide the text workbench, and with it the footer.
  const textHidden = bridge.host === 'powerpoint' && presentationMode !== 'text';
  // The footer: the main way to use the result, the others behind the split button.
  const copyDisabled = active || pendingCell || Boolean(formatError);
  const mainWrite: { kind: WriteKind; label: string } | undefined = canReplace
    ? { kind: 'replace', label: t('替换选区', 'Replace selection') }
    : canInsert
      ? { kind: 'insert', label: t('插入到光标处', 'Insert at cursor') }
      : canDocument
        ? { kind: 'document', label: t('插入报告', 'Insert report') }
        : canTable
          ? { kind: 'table', label: t('创建新工作表', 'Create sheet') }
          : canFormula
            ? {
                kind: 'formula',
                label: formulaTarget
                  ? t(`写入 ${formulaTarget.address}`, `Write to ${formulaTarget.address}`)
                  : t('写入选中单元格', 'Write to selected cell'),
              }
            : canSlides
              ? { kind: 'slides', label: t('创建幻灯片', 'Create slides') }
              : undefined;
  const copyEntry: MenuEntry = {
    kind: 'item',
    id: 'copy',
    label: t('复制', 'Copy'),
    icon: <Copy size={16} />,
    disabled: copyDisabled,
    onSelect: () => void copy(),
  };
  const downloadEntry: MenuEntry = {
    kind: 'item',
    id: 'download',
    label: structured ? t('下载 JSON', 'Download JSON') : t('下载文本', 'Download text'),
    icon: <ArrowDownToLine size={16} />,
    disabled: active || pendingCell,
    onSelect: download,
  };
  const insertEntry: MenuEntry = {
    kind: 'item',
    id: 'insert',
    label: t('插入到光标处', 'Insert at cursor'),
    icon: <FileInput size={16} />,
    disabled: writeBlocked,
    onSelect: () => {
      if (writeMenu.current) void prepare('insert', writeMenu.current);
    },
  };
  const footerAlternatives: MenuEntry[] = [
    ...(canReplace && canInsert ? [insertEntry] : []),
    ...(mainWrite ? [copyEntry] : []),
    ...(mainWrite?.kind === 'formula' ? [] : [downloadEntry]),
  ];
  // What the write does, where the button alone doesn't say, and what refining sends.
  const writeNote = canDocument
    ? t(
        '在当前光标或选区后新起段落，插入标题、正文和表格。原文保留，可在 Word 中继续排版。',
        'Insert headings, text, and tables in a new paragraph after the cursor or selection. The original stays in place. Continue formatting in Word.',
      )
    : canTable
      ? t(
          '确认名称和范围后创建独立工作表，不覆盖原表。公式会在 Excel 中计算并检查错误。',
          'Check the sheet name and range. Excel creates a separate sheet, calculates its formulas, and checks for errors.',
        )
      : canFormula && formulaTarget
        ? t(
            '公式会写入上方的公式目标。确认时会显示位置和原内容。',
            'The formula goes to the target shown above. You can check its address and current contents before writing.',
          )
        : canFormula
          ? t(
              '先在 Excel 中选中一个目标单元格。确认时会显示位置和原内容。',
              'Select one destination cell in Excel. You can check its address and current contents before writing.',
            )
          : canSlides
            ? t(
                '确认后在演示文稿末尾添加页面；生成的是基础文字页，可在 Office 中排版。',
                'Confirmation adds basic text slides at the end of the presentation. Format them in PowerPoint.',
              )
            : canReplace || canInsert
              ? undefined
              : bridge.host === 'excel' && task.output === 'text'
                ? t(
                    '分析和解释供参考，可复制到你的工作记录。',
                    'Copy the analysis or explanation to your notes.',
                  )
                : t(
                    '当前宿主或选区不支持自动写入，可复制结果后手动粘贴。',
                    'This app or selection does not support writing here. Copy and paste the result manually.',
                  );
  const footerNotes = [
    ...(writeNote ? [writeNote] : []),
    ...(isDemoModel
      ? []
      : [
          t(
            '修改要求会连同当前草稿和近期对话发送给模型。',
            'Changes you ask for are sent with the current draft and recent conversation.',
          ),
        ]),
  ];
  // With a result in view, notices sit in its footer, beside the actions they report on;
  // otherwise under the header.
  const noticeInFooter = hasResult && !textHidden;
  const noticeBar = notice && (
    <MessageBar
      intent={notice.error ? 'error' : notice.warning ? 'warning' : 'success'}
      onDismiss={() => setNotice(undefined)}
      className={noticeInFooter ? undefined : 'workbench-notice'}
    >
      {uiMessage(typeof notice.text === 'function' ? notice.text() : notice.text)}
    </MessageBar>
  );
  const resultTitle =
    task.output === 'formula'
      ? t('公式', 'Formula')
      : task.output === 'document'
        ? t('报告', 'Report')
        : task.output === 'table'
          ? t('新工作表', 'New sheet')
          : task.output === 'outline'
            ? t('大纲', 'Outline')
            : bridge.host === 'excel'
              ? t('回答', 'Answer')
              : t('草稿', 'Draft');
  const plural = (count: number, one: string, many: string) => (count === 1 ? one : many);
  const bulletCount = slides?.reduce((count, slide) => count + slide.bullets.length, 0) ?? 0;
  const tableCount = report?.sections.filter((section) => section.table).length ?? 0;
  const formulaCount =
    table?.rows.flat().filter((cell) => cell && typeof cell === 'object').length ?? 0;
  const resultCount = slides
    ? t(
        `${slides.length} 页 · ${bulletCount} 条要点`,
        `${slides.length} ${plural(slides.length, 'slide', 'slides')} · ${bulletCount} ${plural(bulletCount, 'bullet', 'bullets')}`,
      )
    : report
      ? t(
          `${report.sections.length} 节 · ${tableCount} 张表`,
          `${report.sections.length} ${plural(report.sections.length, 'section', 'sections')} · ${tableCount} ${plural(tableCount, 'table', 'tables')}`,
        )
      : table
        ? t(
            `${table.rows.length} 行 · ${table.headers.length} 列 · ${formulaCount} 个公式`,
            `${table.rows.length} ${plural(table.rows.length, 'row', 'rows')} · ${table.headers.length} ${plural(table.headers.length, 'column', 'columns')} · ${formulaCount} ${plural(formulaCount, 'formula', 'formulas')}`,
          )
        : task.output === 'formula'
          ? undefined
          : characters(result.length);
  // Figures the draft kept, lost or added, checked locally against what it was made from.
  const keepsFigures = task.id === 'rewrite' || task.id === 'translate';
  const figureCheck = useMemo(() => {
    if (!hasResult || !generatedFrom || (task.output !== 'text' && task.output !== 'document'))
      return undefined;
    const reference = [
      generatedFrom.instruction,
      ...(task.output === 'document'
        ? files.materials.flatMap((material) => [material.text, JSON.stringify(material.tables)])
        : []),
    ].join('\n');
    return checkFigures({
      // The text as reviewed: a rejected change puts its figures back.
      result: report ? reportFigureText(report) : finalText,
      source: generatedFrom.source,
      reference,
      keep: keepsFigures,
    });
  }, [hasResult, generatedFrom, task.output, files, report, finalText, keepsFigures]);
  // The first eight figures; Chinese then gives the total (等 N 个), English what's left.
  const figureList = (figures: string[]) =>
    figures.slice(0, 8).join(t('、', ', ')) +
    (figures.length > 8 ? t(` 等 ${figures.length} 个`, ` and ${figures.length - 8} more`) : '');
  const resultChecks = [
    figureCheck && keepsFigures && figureCheck.sourceCount > 0 && !figureCheck.missing.length && (
      <p key="kept" className="result-check" role="status">
        <CheckCheck size={16} />
        {t(
          `原文中的 ${figureCheck.sourceCount} 个数字都已保留`,
          `All ${figureCheck.sourceCount} ${plural(figureCheck.sourceCount, 'figure', 'figures')} kept`,
        )}
      </p>
    ),
    figureCheck && figureCheck.missing.length > 0 && (
      <p key="missing" className="result-check" role="status">
        <Info size={16} />
        {t(
          `草稿缺少：${figureList(figureCheck.missing)}`,
          `Missing from the draft: ${figureList(figureCheck.missing)}`,
        )}
      </p>
    ),
    figureCheck && figureCheck.added.length > 0 && (
      <p key="added" className="result-check" role="status">
        <Info size={16} />
        {t(
          `原文中没有：${figureList(figureCheck.added)}`,
          `Not in your source: ${figureList(figureCheck.added)}`,
        )}
      </p>
    ),
    Boolean(denseSlides?.length) && (
      <p key="dense" className="write-warning">
        {t(
          `第 ${denseSlides!.join('、')} 页文字较多，自动适配可能缩小字号。建议拆分页面或精简要点后创建。`,
          `Text is dense on slides ${denseSlides!.join(', ')}. Split the slides or shorten the bullets to avoid small text.`,
        )}
      </p>
    ),
    outdated && (
      <p key="outdated" className="write-warning" role="status">
        {t(
          '参考内容或要求已更改。旧预览已保留，重新生成后才能写入。',
          'The source or instructions have changed. Generate a new preview before writing.',
        )}
      </p>
    ),
    formatError && (
      <div key="format" role="alert" className="notice error">
        {uiMessage(formatError)}
      </div>
    ),
  ].filter(Boolean);
  function toggleStructuredEditor() {
    if (structuredEditing) {
      setSlideDraft(null);
      setReportDraft(null);
      setTableDraft(null);
    } else {
      setSlideDraft(slides || null);
      setReportDraft(report || null);
      setTableDraft(table || null);
    }
  }

  return (
    <>
      <h1 id="page-title-work" className="sr-only" tabIndex={-1}>
        {HOST_NAMES[bridge.host]}
        {t(' 工作台', ' Workspace')}
      </h1>
      <WorkbenchHeader
        slots={header}
        choiceLabel={
          bridge.host === 'powerpoint' ? t('PPT 工作模式', 'PowerPoint mode') : t('任务', 'Tasks')
        }
        choices={bridge.host === 'powerpoint' ? presentationModes() : tasks}
        selected={bridge.host === 'powerpoint' ? presentationMode : taskId}
        onSelect={(id) =>
          bridge.host === 'powerpoint'
            ? setPresentationMode(id as PresentationMode)
            : selectTask(id)
        }
        models={[
          ...(bridge.mode === 'demo'
            ? [
                {
                  id: '__demo__',
                  label: t('演示模型 · 无需 API Key', 'Demo model · No API key required'),
                  short: t('演示模型', 'Demo model'),
                },
              ]
            : []),
          ...profiles.profiles.map((p) => ({
            id: p.id,
            label: `${p.name} · ${p.model}${customFormatSuffix(p)}`,
            short: p.name,
          })),
        ]}
        modelId={modelId}
        onChooseModel={(id) => void chooseModel(id)}
        onSettings={onSettings}
        disabled={active}
        panelId="workbench-panel"
      />
      <div
        id="workbench-panel"
        role={header?.wide ? 'tabpanel' : undefined}
        aria-labelledby={
          header?.wide
            ? `task-${bridge.host === 'powerpoint' ? presentationMode : taskId}`
            : undefined
        }
      >
        {!noticeInFooter && noticeBar}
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
        {bridge.mode === 'demo' &&
          onDemoScenarioChange &&
          (bridge.host !== 'powerpoint' || presentationMode === 'text') && (
            <div className="demo-scenario">
              <label>
                {t('示例文档', 'Sample document')}
                <select
                  disabled={active || pendingCell}
                  value={demoScenario}
                  onChange={(e) => onDemoScenarioChange(e.target.value as DemoScenario)}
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
        {bridge.host === 'powerpoint' && (
          <PresentationWorkspace
            bridge={bridge}
            model={model}
            demoModel={isDemoModel}
            sharedUnavailable={sharedUnavailable}
            mode={presentationMode}
            onModeChange={setPresentationMode}
            onBusyChange={setPresentationBusy}
          />
        )}
        <div hidden={textHidden}>
          <div className="workspace-grid">
            <section className="compose-area" aria-label={t('输入与任务', 'Input and tasks')}>
              {bridge.host === 'powerpoint' && (
                <Segmented
                  label={t('文案任务', 'Text task')}
                  items={tasks}
                  selected={taskId}
                  onSelect={selectTask}
                  disabled={active}
                />
              )}
              <SourceRow
                summary={sourceSummary}
                target={
                  task.output === 'formula' && bridge.formulaTarget
                    ? {
                        label: t('公式目标：', 'Formula target: '),
                        value:
                          formulaTarget?.label ??
                          t(
                            '先在 Excel 中选中要放公式的单元格，生成时会读取它周围的表格。',
                            'First select the cell for the formula in Excel; generating reads the table around it.',
                          ),
                      }
                    : undefined
                }
                readLabel={
                  sourceStatus === 'read' || sourceStatus === 'written'
                    ? t('重新读取', 'Read again')
                    : readName
                }
                reading={busy === 'reading'}
                readDisabled={active || !bridge.capabilities.read}
                onRead={read}
                expanded={!source || sourceOpen}
                canCollapse={Boolean(source)}
                onToggle={() => setSourceOpen(!(!source || sourceOpen))}
                notes={
                  snapshot.current?.warning && (
                    <p className="write-warning">{uiMessage(snapshot.current.warning)}</p>
                  )
                }
              >
                <label className="source-label" htmlFor="source-text">
                  {t('参考内容', 'Source text')}
                </label>
                <textarea
                  id="source-text"
                  className="source-input"
                  value={source}
                  disabled={active}
                  onChange={(e) => editSource(e.target.value)}
                  placeholder={
                    bridge.host === 'excel'
                      ? t(
                          '在 Excel 中选中数据或公式，点击「读取选区」。也可以粘贴表格内容。',
                          'Select data or a formula in Excel, then choose Read selection. You can also paste table data here.',
                        )
                      : bridge.host === 'powerpoint'
                        ? t(
                            '在幻灯片中进入文本编辑状态并选中文字，点击「读取选区」。也可以直接粘贴文案。',
                            'Select text in a slide and choose Read selection, or paste text here.',
                          )
                        : t(
                            '选中文档中的一段文字，再点击「读取选区」。也可以直接在这里粘贴内容。',
                            'Select text in the document and choose Read selection, or paste it here.',
                          )
                  }
                  aria-invalid={Boolean(sourceError)}
                  aria-describedby={`source-count${sourceError ? ' source-error' : ''}`}
                />
                <p className="source-count" id="source-count">
                  {source.length.toLocaleString()}
                  {t(' / 30,000 字符', ' / 30,000 characters')}
                </p>
                {sourceError && (
                  <p id="source-error" className="field-error" role="alert">
                    {sourceError}
                  </p>
                )}
              </SourceRow>
              {bridge.host === 'word' && (
                <div className="report-files" hidden={task.id !== 'report'}>
                  <MaterialsPicker
                    purpose="report"
                    context={files}
                    busy={active}
                    run={runFiles}
                    onChange={(next) => {
                      setFiles(next);
                      invalidate();
                    }}
                  />
                </div>
              )}
              <Instructions
                required={Boolean(task.needsInstruction)}
                value={instruction}
                onChange={(value) => {
                  setInstruction(value);
                  invalidate();
                }}
                placeholder={instructionPlaceholder}
                disabled={active}
                error={instructionError}
                inputRef={instructionInput}
                onSubmit={() => void generate()}
                chips={chipsFor(task.id, bridge.host)}
                onChip={(chip) => {
                  setInstruction(withChip(instruction, chip.text));
                  invalidate();
                  instructionInput.current?.focus();
                }}
                language={
                  task.id === 'translate' ? (
                    <label className="language-field">
                      {t('目标语言', 'Target language')}
                      <select
                        value={language}
                        disabled={active}
                        onChange={(e) => {
                          setLanguage(e.target.value);
                          invalidate();
                        }}
                      >
                        {TRANSLATION_LANGUAGES.map(([id, en]) => (
                          <option key={id} value={id}>
                            {t(id, en)}
                          </option>
                        ))}
                      </select>
                    </label>
                  ) : undefined
                }
              />
              <GenerateBar
                state={busy === 'generating' ? 'generating' : hasResult ? 'again' : 'first'}
                onGenerate={() => void generate()}
                onStop={() => request.current?.abort()}
                disabled={active || Boolean(generateBlocker)}
                describedBy={showBlocker ? 'generate-blocker' : undefined}
                generateRef={generateButton}
                stopRef={stopButton}
                outline={
                  task.id === 'report'
                    ? {
                        onClick: () => void makeReportPlan(),
                        disabled: active || Boolean(generateBlocker),
                      }
                    : undefined
                }
              />
              {showBlocker && (
                <div className="generate-blocker">
                  <p id="generate-blocker">{generateBlocker!.text}</p>
                  {generateBlocker!.settings && (
                    <button
                      type="button"
                      className="text-button"
                      disabled={active}
                      onClick={onSettings}
                    >
                      {t('添加模型', 'Add a model')}
                      <ArrowRight size={14} aria-hidden="true" />
                    </button>
                  )}
                </div>
              )}
              {reportPlan && hasResult && (
                <details
                  className="report-plan-details"
                  open={reportPlanOpen}
                  onToggle={(event) => setReportPlanOpen(event.currentTarget.open)}
                >
                  <summary>
                    {t(
                      `报告提纲（${reportPlan.sections.length} 节）`,
                      `Report outline (${reportPlan.sections.length === 1 ? '1 section' : `${reportPlan.sections.length} sections`})`,
                    )}
                  </summary>
                  {reportPlanPanel}
                </details>
              )}
              {!isDemoModel && (
                <p className="privacy-note">
                  <ShieldCheck size={14} />
                  {task.id === 'report' && files.materials.length > 0
                    ? t(
                        '生成时发送参考内容、要求和勾选的参考文件；继续调整时还会发送当前预览与近期编辑对话。',
                        'Generation sends the source, instructions and checked files. Follow-ups also send the current preview and recent editing conversation.',
                      )
                    : t(
                        '生成时发送参考内容和要求；继续调整时还会发送当前预览与近期编辑对话。',
                        'Generation sends the source and instructions. Follow-ups also send the current preview and recent editing conversation.',
                      )}
                </p>
              )}
            </section>
            <ResultPanel
              panelRef={outputRef}
              hasResult={hasResult}
              title={resultTitle}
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
                  : resultCount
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
              status={
                written
                  ? { text: t('已写入', 'Written'), tone: 'done' }
                  : outdated
                    ? { text: t('旧预览', 'Outdated'), tone: 'warning' }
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
                  retryDisabled: active || Boolean(generateBlocker),
                  onRetry: () =>
                    void (generationError.retry === 'outline'
                      ? makeReportPlan()
                      : generate(generationError.retry === 'follow-up')),
                }
              }
              emptyText={t(
                '结果会显示在这里，写入前由你检查。',
                'Your result appears here for review before anything is written.',
              )}
              editControls={
                <div className="result-edit-controls">
                  <Button
                    variant="subtle"
                    size="compact"
                    icon={editing ? <Check size={16} /> : <Pencil size={16} />}
                    disabled={active || pendingCell}
                    onClick={() => {
                      if (!editing) {
                        editOriginal.current = { text: result, written };
                        setSlideDraft(slides || null);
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
                        setSlideDraft(null);
                        setReportDraft(null);
                        setTableDraft(null);
                      }}
                    >
                      {t('取消本轮编辑', 'Cancel')}
                    </Button>
                  )}
                  {editing && structured && (
                    <Button
                      variant="subtle"
                      size="compact"
                      disabled={
                        active ||
                        pendingCell ||
                        (!structuredEditing && !slides && !report && !table)
                      }
                      onClick={toggleStructuredEditor}
                    >
                      {structuredEditing
                        ? t('编辑 JSON', 'Edit JSON')
                        : t('可视化编辑', 'Visual editor')}
                    </Button>
                  )}
                </div>
              }
              placeholder={!hasResult && reportPlan ? reportPlanPanel : undefined}
              checks={resultChecks}
              after={
                <>
                  <EditingConversation
                    id="workbench-editing"
                    turns={editingTurns}
                    value={followUp}
                    onChange={setFollowUp}
                    onSubmit={() => {
                      if (followUp.length <= MAX_EDITING_FOLLOW_UP_LENGTH) void generate(true);
                    }}
                    onReset={() => {
                      setEditingTurns([]);
                      setFollowUp('');
                    }}
                    disabled={active || pendingCell || editing}
                    unavailable={(!model && !isDemoModel) || (!isDemoModel && sharedUnavailable)}
                    stale={outdated}
                  />
                  <ActionFooter
                    primary={
                      mainWrite
                        ? {
                            label: mainWrite.label,
                            icon: <FileInput size={16} />,
                            disabled: writeBlocked,
                            onClick: (event) => void prepare(mainWrite.kind, event.currentTarget),
                          }
                        : {
                            label: t('复制', 'Copy'),
                            icon: <Copy size={16} />,
                            disabled: copyDisabled,
                            onClick: () => void copy(),
                          }
                    }
                    alternatives={footerAlternatives}
                    toggleRef={writeMenu}
                    onDiscard={discard}
                    discardDisabled={active}
                    notes={footerNotes}
                    notice={noticeInFooter ? noticeBar : undefined}
                  />
                </>
              }
            >
              {task.output === 'formula' && formulaTarget && (
                <p className="formula-target">
                  {t('公式目标：', 'Formula target: ')}
                  {formulaTarget.label}
                </p>
              )}
              <div
                data-theme="light"
                className={`result-content${editing ? ' result-content--editing' : showMarkup && markup ? ' result-content--markup' : ''}`}
                tabIndex={editing ? undefined : 0}
                role="region"
                aria-label={t('结果内容', 'Result content')}
              >
                {editing ? (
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
                  ) : task.output === 'outline' && slideDraft ? (
                    <OutlineEditor
                      slides={slideDraft}
                      disabled={active}
                      onChange={(next) => {
                        setSlideDraft(next);
                        setResult(JSON.stringify({ slides: next }, null, 2));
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
                        onChange={(e) => {
                          setResult(e.target.value);
                          setWritten(false);
                        }}
                      />
                    </label>
                  )
                ) : report ? (
                  <ReportPreview report={report} />
                ) : table ? (
                  <TablePreview table={table} />
                ) : slides ? (
                  <ol className="slide-outline">
                    {slides.map((slide, i) => (
                      <li key={i}>
                        <span className="slide-number">{String(i + 1).padStart(2, '0')}</span>
                        <div>
                          <h3>{slide.title}</h3>
                          <ul>
                            {slide.bullets.map((bullet, b) => (
                              <li key={b}>{bullet}</li>
                            ))}
                          </ul>
                        </div>
                      </li>
                    ))}
                  </ol>
                ) : showMarkup && markup ? (
                  <MarkupView markup={markup} rejected={rejected} onDecide={decide} />
                ) : bridge.host === 'word' && task.output === 'text' ? (
                  <WordTextPreview text={finalText} className="result-text" />
                ) : (
                  <pre className={`result-text ${task.output === 'formula' ? 'formula-text' : ''}`}>
                    {task.output === 'text' ? finalText : result}
                  </pre>
                )}
              </div>
            </ResultPanel>
          </div>
        </div>
        {plan && (
          <ConfirmWrite
            plan={plan}
            kind={writeKind}
            output={writeValue}
            outputKind={task.output}
            wordText={bridge.host === 'word' && task.output === 'text'}
            returnFocus={writeTrigger.current}
            busy={busy === 'writing'}
            error={uiMessage(writeError)}
            onCancel={dismissPlan}
            onConfirm={commit}
          />
        )}
      </div>
    </>
  );
}
