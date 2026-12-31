import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { flushSync } from 'react-dom';
import { getUiLanguage, t, useUiLanguage } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { wordMarkdownFormat } from '../../../offline/app/word-markdown.mjs';
import { supportsPresentationPro } from '../../../scripts/model-protocol.mjs';
import {
  appendEditingTurn,
  buildEditingFollowUp,
  type EditingTurn,
} from '../../core/editing-conversation';
import {
  checkAnswer,
  converses,
  generalMessages,
  nextHistory,
  withHistory,
} from '../../core/conversation';
import { checkFigures } from '../../core/figures';
import { blankIn, keepAnswer, nameFor, type KeptTurn } from '../../core/kept';
import {
  TRANSLATION_LANGUAGES,
  agreement,
  chooseTask,
  slideCount,
  targetLanguage,
} from '../../core/intent';
import { markupOf, mergeMarkup } from '../../core/markup';
import { complete, ModelError } from '../../core/model-client';
import { customFormatSuffix } from '../../core/model-presets';
import { parseFormula, parseOutline } from '../../core/output';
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
  isAnswer,
} from '../../core/tasks';
import type {
  FormulaTarget,
  HostBridge,
  HostKind,
  OutputKind,
  ReportContent,
  SelectionSnapshot,
  SlideContent,
  TableContent,
  TaskSpec,
  WriteKind,
  WritePlan,
} from '../../core/types';
import { needsConfirmation } from '../../core/write-policy';
import { EMPTY_RANGE, NO_SELECTION, officeError } from '../../office/bridge';
import { getComplexSamples, type DemoScenario } from '../../office/complex-samples';
import { demoBookAnswer } from '../../agent/book/demo';
import { bookShown } from '../../agent/book/shown';
import type { BookTurn, TurnOptions as BookOptions } from '../../agent/book/turn';
import { phaseLabel as bookPhase } from '../../agent/book/wording';
import { demoDocAnswer } from '../../agent/doc/demo';
import { docShown } from '../../agent/doc/shown';
import type { DocTurn } from '../../agent/doc/turn';
import { phaseLabel as docPhase } from '../../agent/doc/wording';
import { demoAnswer } from '../../agent/deck/demo';
import { deckShown } from '../../agent/deck/shown';
import type { DeckTurn, TurnOptions as DeckOptions } from '../../agent/deck/turn';
import { demoComplete } from '../../office/demo';
import { phaseLabel as deckPhase } from '../../agent/deck/wording';
import { REDESIGN_LIMITS, type Redesign } from '../../presentation/redesign';
import { objectsToChange } from '../../presentation/selected-objects';
import { hasFigures, mayHaveFigures } from '../../presentation/text-data';
import type { Material, MaterialContext, PresentationSnapshot } from '../../presentation/types';
import { HeaderPortal, type HeaderSlots } from '../../shell/header-slots';
import type { Kept } from '../../shell/useKept';
import { ModelMenu } from '../../shell/ModelMenu';
import { AutoGrowTextarea } from '../../ui/AutoGrowTextarea';
import { Button, IconButton } from '../../ui/Button';
import { Chip } from '../../ui/Chip';
import { focusIsLost } from '../../ui/focus';
import {
  ChatAdd,
  Check,
  DesignIdeas,
  FileTable,
  FileText,
  FolderOpen,
  Formula,
  ListOrdered,
  PanelsTopLeft,
  Pencil,
  ShieldCheck,
  SlideEdit,
  Slides,
  Sparkles,
  Star,
  TableAdd,
  Trending,
  X,
} from '../../ui/icons';
import type { MenuEntry } from '../../ui/MenuButton';
import { MessageBar } from '../../ui/MessageBar';
import { Segmented } from '../../ui/Segmented';
import { ConfirmWrite } from '../ConfirmWrite';
import { DataChart } from '../DataChart';
import { DEFAULT_DESIGN, DeckGenerator, type DeckDesign } from '../DeckGenerator';
import type { CardFrame } from '../presentation/card-frame';
import { MaterialsPicker, type MaterialLibrary } from '../MaterialsPicker';
import { OutlineEditor } from '../OutlineEditor';
import {
  PresentationEdit,
  openWorkingPresentation,
  type WorkingPresentation,
} from '../PresentationEdit';
import { englishCount, type CardHandle, type CardStatus } from '../presentation-runtime';
import { ReportEditor } from '../ReportEditor';
import { ReportPlan } from '../ReportPlan';
import type { SettingsFix } from '../settings/ConnectionForm';
import { TableEditor } from '../TableEditor';
import { chipsFor } from '../workbench/chips';
import type { RunFailure } from '../workbench/failure';
import { FailureNote, type FailureNoteProps } from '../workbench/FailureNote';
import { figureNotes } from '../workbench/figure-notes';
import { MarkupView } from '../workbench/MarkupView';
import { Composer, type ActionChoice } from './Composer';
import { cardTask, pastedSource, pptActions } from './powerpoint/actions';
import { DeckAnswer } from './powerpoint/DeckAnswer';
import { editModes, useEditMode, useTrackChanges, type EditMode } from './chat/edit-mode';
import { KeptAnswer } from './chat/KeptAnswer';
import { useKeeping, type ToKeep } from './useKeeping';
import { BookAnswer } from './excel/BookAnswer';
import { useBookChat } from './excel/useBookChat';
import { useDeckChat } from './powerpoint/useDeckChat';
import { DocAnswer } from './word/DocAnswer';
import { useDocChat } from './word/useDocChat';
import { MoreTools, type MoreToolsPage } from './powerpoint/MoreTools';
import { PptCard, cardTitle, startTitle } from './powerpoint/PptCard';
import {
  NO_CHART_DATA,
  chartSource,
  objectsLabel,
  readRedesign,
  readSlides,
  readSlideSource,
  slidesLabel,
  writtenSource,
  type ChartSource,
} from './powerpoint/read';
import { usePresentationRuntime } from './powerpoint/runtime';
import { boxPresentation } from './powerpoint/wording';
import { ResultCard } from './ResultCard';
import {
  copyText,
  formulaSource,
  resultCount,
  resultText,
  resultTitle,
  refineExample,
  nextPlaceholder,
  taskPlaceholder,
  undoHint,
  waitingLabel,
  writeOptions,
  writtenText,
  type Write,
} from './result-meta';
import {
  contextLabel,
  historyLabel,
  isEmptySelection,
  pastedLabel,
  targetLabel,
  taskTag,
  type FrozenRun,
  type Run,
  type SentContext,
} from './run';
import { FrozenAnswer, FrozenSummary, RunMessages } from './RunMessages';
import { Starters, type Start } from './Starters';

export interface AssistantProps {
  bridge: HostBridge;
  profiles: ProfileState;
  onChooseModel: (id: string) => void | Promise<void>;
  onSettings: (fix?: SettingsFix) => void;
  /** Counts returns from Settings after a connection made for this page. */
  returned?: number;
  onBusyChange: (busy: boolean) => void;
  /** The conversations and requests that are kept on this computer, where they can be. */
  kept?: Kept;
  demoScenario?: DemoScenario;
  onDemoScenarioChange?: (scenario: DemoScenario) => void;
  /** The app header's slots; undefined renders the controls inline, null hides them. */
  header?: HeaderSlots | null;
  /** Shown at the end of the conversation, above the box: the browser demo's document. */
  after?: ReactNode;
}

type BookRequest = BookOptions['request'];
type DeckRequest = DeckOptions['request'];
const DEMO_MODEL = '__demo__';
const NO_FILES: MaterialContext = { materials: [], includeImages: false };
const NO_LIBRARY: MaterialLibrary = { materials: [], issues: [] };
/** Pasted text shows its length from here on, as it nears the limit. */
const PASTE_COUNT_FROM = MAX_SOURCE_LENGTH - 5_000;
/** Results kept as JSON: downloads save them as .json. */
const structured = (output: OutputKind) =>
  output === 'document' || output === 'table' || output === 'outline';
const NO_REJECTIONS: ReadonlySet<number> = new Set();
/**
 * Actions that stay beside the conversation: a formula and a table to check first in Excel, and in
 * Word a report with its outline and sources.
 */
const BESIDE_CHAT = ['formula', 'table', 'report'];
/**
 * What can be asked for by name: in the action menu, or in "+" where the box is a conversation
 * that decides by itself what to do.
 */
function tasksFor(host: HostKind, chats: boolean): TaskSpec[] {
  if (host === 'powerpoint') return pptActions();
  const tasks = assistantTasks(host);
  return chats ? tasks.filter(({ id }) => BESIDE_CHAT.includes(id)) : tasks;
}
/** So many saved requests are among the starters and in "+". The page has them all. */
const MOST_SAVED = 6;
/** So many requests of an earlier conversation are shown at first. */
const MOST_EARLIER = 4;
/** So much is kept of the text on a tool's card. */
const MOST_KEPT = 40_000;
/** A request of an earlier conversation, in the thread. */
function runOf(kept: KeptTurn, id: number): FrozenRun {
  const { words, read, files, card } = kept;
  return {
    ...{ id, kept, output: 'text', text: card?.text ?? '', result: card?.text ?? '' },
    messages: [
      {
        ...{ id, kind: 'request', text: words, files },
        tag: () => '',
        detail: read ? () => read : undefined,
      },
    ],
    title: () => card?.title ?? '',
    outcome: card?.outcome ?? 'unused',
  };
}
/**
 * Where an earlier conversation ends: when that was, about which file if it isn't the open one, and
 * what is different from here on.
 */
function EarlierEnd({ used, name, changed }: { used?: number; name?: string; changed: boolean }) {
  const when =
    used &&
    new Date(used).toLocaleString(getUiLanguage(), {
      ...{ month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' },
    });
  const notes = [
    name &&
      t('接下来的要求针对现在打开的文件。', 'What you send now is about the file that is open.'),
    changed &&
      t('以前的改动不能再在这里撤销。', 'Changes from before can’t be undone here any more.'),
  ].filter(Boolean);
  return (
    <div className="assistant-earlier">
      <p>
        <span>{[t('上次对话', 'Earlier'), when, name].filter(Boolean).join(' · ')}</span>
      </p>
      {notes.length > 0 && (
        <p className="field-help">{notes.join(getUiLanguage() === 'en' ? ' ' : '')}</p>
      )}
    </div>
  );
}
/** An outline slide with more text than this may shrink when PowerPoint fits it. */
const DENSE_SLIDE = 450;
const TOOL_ICONS: Record<string, ReactNode> = {
  deck: <Slides size={16} />,
  slides: <SlideEdit size={16} />,
  redesign: <DesignIdeas size={16} />,
  chart: <Trending size={16} />,
  formula: <Formula size={16} />,
  table: <TableAdd size={16} />,
  report: <FileTable size={16} />,
};
/** What a deck card starts from: the words, the page count read from them, and any paste. */
interface DeckEntry {
  brief: string;
  count: number;
  pasted?: Material;
  /** The open presentation, for a deck that is made from it. */
  source?: Material;
}
/** A slide change: its words, the slides read on Send, and text pasted with it. */
interface SlidesEntry {
  words: string;
  snapshot: PresentationSnapshot;
  /** The selected objects it is about; without them it is about the slides. */
  objects?: string[];
  pasted?: Material;
}
/** Slides made again: their words, the slides read on Send, and text pasted with them. */
interface RedesignEntry extends DeckEntry {
  redesign: Redesign;
}
/** A chart: its words, and its data: pasted, a file table's id, or the text it is taken from. */
interface ChartEntry extends Omit<ChartSource, 'label'> {
  words: string;
}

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
  if (output === 'outline') parseOutline(text);
}

/** The name a translation request gives its target, in the interface language. */
function languageName(id: string) {
  return (
    TRANSLATION_LANGUAGES.find(([code]) => code === id)?.[getUiLanguage() === 'en' ? 1 : 0] ?? id
  );
}

/**
 * The pane for Word, Excel and PowerPoint: one request box with starters, the conversation
 * above it, and the model in the header. Nothing is read before Send, and nothing is written
 * without a click. PowerPoint's full tools are a page of their own, More tools.
 */
export function Assistant({
  bridge,
  profiles,
  onChooseModel,
  onSettings,
  returned = 0,
  onBusyChange,
  kept,
  demoScenario = 'basic',
  onDemoScenarioChange,
  header,
  after,
}: AssistantProps) {
  const host = bridge.host;
  const uiLanguage = useUiLanguage();
  // The box is a conversation about the whole file. A Word or Excel that is too old keeps its
  // actions.
  const chats = converses(bridge);
  const tasks = tasksFor(host, chats);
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
  // What the text request under way will bring, for the card to say while it waits.
  const [stage, setStage] = useState<'result' | 'refine' | 'outline'>('result');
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
  // Of a conversation from before: when it was held, about which other file, and whether all of
  // its requests are shown.
  const [before, setBefore] = useState<{ used?: number; name?: string; all: boolean }>();
  const [live, setLive] = useState<Run>();
  const [result, setResult] = useState('');
  const [resultModel, setResultModel] = useState<{ label: string } | 'demo'>();
  // A failed or stopped request, and what 重试 runs again: the words of a failed refinement,
  // an outline, or a report built from an outline.
  const [generationError, setGenerationError] = useState<{
    failure: RunFailure;
    refine?: string;
    outline?: boolean;
    plan?: ReportOutline;
  }>();
  // The live result's turns, for refining: the first request, then each refinement.
  const [editingTurns, setEditingTurns] = useState<EditingTurn[]>([]);
  const [editing, setEditing] = useState(false);
  const [reportDraft, setReportDraft] = useState<ReportContent | null>(null);
  const [tableDraft, setTableDraft] = useState<TableContent | null>(null);
  const [slideDraft, setSlideDraft] = useState<SlideContent[] | null>(null);
  // A table cell typed but not applied: refining or writing would miss it.
  const [pendingCell, setPendingCell] = useState(false);
  const editOriginal = useRef<{ text: string; written?: Write }>({ text: '' });
  // Accept/reject choices for a rewrite's changes; a new result starts with all accepted.
  const [decisions, setDecisions] = useState<{ result: string; rejected: ReadonlySet<number> }>({
    result: '',
    rejected: NO_REJECTIONS,
  });
  const [markupView, setMarkupView] = useState<'markup' | 'final'>('markup');
  // Counts finished generations; each one brings the new result into view.
  const [revealed, setRevealed] = useState(0);
  // What became of the live result, for its summary once the run is frozen.
  const [written, setWritten] = useState<Write>();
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
  const retryButton = useRef<HTMLButtonElement>(null);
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
  // PowerPoint's GPT-6 Pro reasoning: on for the model it was turned on for, for every request.
  const [proProfile, setProProfile] = useState<string>();
  const proAvailable =
    host === 'powerpoint' &&
    !isDemoModel &&
    Boolean(model && supportsPresentationPro(model.baseUrl, model.apiFormat, model.model));
  const modelStamp = `${model?.id || DEMO_MODEL}:${model?.model || ''}`;
  const usePro = proAvailable && proProfile === modelStamp;
  // PowerPoint's More tools: shown instead of the conversation, mounted from its first opening.
  const [moreOpen, setMoreOpen] = useState(false);
  const [moreMounted, setMoreMounted] = useState(false);
  const [morePage, setMorePage] = useState<MoreToolsPage>('slides');
  const [moreBusy, setMoreBusy] = useState(false);
  const moreHeading = useRef<HTMLHeadingElement>(null);
  // A deck from the box continuing in a working copy, for More tools › 工作副本.
  const [generatedCopy, setGeneratedCopy] = useState<{ id: number; copy: WorkingPresentation }>();
  // PowerPoint's cards: what the live one says about itself, and how a reply reaches it.
  const [cardStatus, setCardStatus] = useState<CardStatus>();
  const cardHandle = useRef<CardHandle>(null);
  // The deck design belongs to the pane: the next deck, and one after 放弃, start from it.
  const [deckDesign, setDeckDesign] = useState<DeckDesign>(DEFAULT_DESIGN);
  const active = Boolean(busy) || switchingModel;
  // A card works from the files attached now, and from text pasted with its request.
  const deckEntry = live?.card?.kind === 'deck' ? (live.card.entry as DeckEntry) : undefined;
  const slidesEntry = live?.card?.kind === 'slides' ? (live.card.entry as SlidesEntry) : undefined;
  const redesignEntry =
    live?.card?.kind === 'redesign' ? (live.card.entry as RedesignEntry) : undefined;
  const chartEntry = live?.card?.kind === 'chart' ? (live.card.entry as ChartEntry) : undefined;
  const pastedWith = (deckEntry ?? slidesEntry ?? redesignEntry)?.pasted;
  const fromSlides = redesignEntry?.redesign.source ?? deckEntry?.source;
  const cardContext = useMemo(
    () =>
      pastedWith || fromSlides
        ? {
            ...files,
            materials: [
              ...(fromSlides ? [fromSlides] : []),
              ...files.materials,
              ...(pastedWith ? [pastedWith] : []),
            ],
          }
        : files,
    [files, pastedWith, fromSlides],
  );
  // PowerPoint's refusals worded for the box, which has no Read step. More tools, which has one,
  // gets the bridge as it is.
  const presentation = useMemo(
    () => bridge.presentation && boxPresentation(bridge.presentation),
    [bridge.presentation],
  );
  const ppt = usePresentationRuntime({
    context: cardContext,
    access: presentation,
    busy: active,
    demo: isDemoModel,
    modelStamp,
    model,
    pro: usePro,
    operation,
    controller: request,
    disposed,
    onBusy: setBusy,
    checkModel,
  });
  // The pane is busy while the box or a More tools operation runs.
  const paneBusy = active || moreBusy;
  // PowerPoint's conversation: it reads the whole deck and decides by itself what to do.
  const deckChat = useDeckChat(host === 'powerpoint' ? presentation : undefined);
  // Excel's reads the whole workbook, or only the selected cells while that is on.
  const bookChat = useBookChat(bridge.workbook);
  // And Word's the whole document, or only the selected text.
  const docChat = useDocChat(bridge.document);
  const [onlySelected, setOnlySelected] = useState(false);
  const [trackChanges, setTrackChanges] = useTrackChanges();
  const chat = host === 'excel' ? bookChat : host === 'word' ? docChat : deckChat;
  const [editMode, setEditMode] = useEditMode();
  const hasResult = Boolean(resultModel);
  const task = live?.task;

  const conversation = frozen.length > 0 || Boolean(live);
  // Of a conversation from before the last requests are shown.
  const keptRuns = frozen.filter((run) => run.kept);
  const hidden = before && !before.all ? Math.max(0, keptRuns.length - MOST_EARLIER) : 0;
  const lastKept = keptRuns[keptRuns.length - 1];
  const changedBefore = keptRuns.some(
    ({ kept: { answer } = {} }) => answer?.done.length && !answer.undone,
  );

  // A card takes a reply while it shows a plan, deck, proposal or chart that can take one.
  const refinable = Boolean(live) && (live?.card ? Boolean(cardStatus?.ready) : hasResult);
  // An answer takes a follow-up instead: a new question sent with the earlier ones.
  const followable = refinable && !live?.card && Boolean(task && isAnswer(task));
  const liveWritten = live?.card ? Boolean(cardStatus?.written) : Boolean(written);
  const actions: ActionChoice[] = [
    { id: 'auto', label: t('自动', 'Auto') },
    ...(followable
      ? [{ id: 'followup', label: t('追问', 'Follow up') }]
      : refinable
        ? [{ id: 'refine', label: t('修改结果', 'Refine') }]
        : []),
    ...tasks.map(({ id, label }) => ({ id, label })),
  ];
  const actionChoice =
    actionId === 'default'
      ? refinable && !liveWritten
        ? followable
          ? 'followup'
          : 'refine'
        : 'auto'
      : actionId;
  const action = actions.find((choice) => choice.id === actionChoice) ?? actions[0];
  const pinnedTask = tasks.find((item) => item.id === action.id);
  /** The assistant has changes ready, and a yes in words applies them too. */
  const proposed = live?.card?.kind === 'assist' && Boolean(chat.states[live.id]?.proposal);
  const placeholder =
    busy === 'generating'
      ? t('可以先输入下一条要求', 'You can type your next request')
      : proposed && action.id === 'auto'
        ? t('回复“好”就应用，也可以说要改哪里', 'Reply “yes” to apply, or say what to change')
        : action.id === 'refine'
          ? refineExample(live?.card?.kind ?? task?.output)
          : action.id === 'followup'
            ? t('继续提问，例如：举个例子', 'Ask a follow-up question')
            : action.id === 'auto' && (liveWritten || (chats && conversation))
              ? nextPlaceholder(host, chats)
              : taskPlaceholder(action.id, host, chats);
  const pasteTooLong = pasted.length > MAX_SOURCE_LENGTH;
  // Auto, Refine and Follow up need words; a pinned task runs without them unless it needs them.
  const canSend =
    !busy &&
    (action.id === 'refine' ? !pendingCell : !pasteTooLong) &&
    (Boolean(text.trim()) || Boolean(pinnedTask && !pinnedTask.needsInstruction));

  const { report, table, slides, formatError } = useMemo((): {
    report?: ReportContent;
    table?: TableContent;
    slides?: SlideContent[];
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
      if (task.output === 'outline') return { slides: parseOutline(result), formatError: '' };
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
    onBusyChange(paneBusy);
    return () => onBusyChange(false);
  }, [paneBusy, onBusyChange]);
  // Pro stays with the model it was turned on for: another model, even the same one again
  // later, starts without it.
  useEffect(() => {
    setProProfile((current) => (current === modelStamp ? current : undefined));
  }, [modelStamp]);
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
  // Back from connecting a model: on to 重试 on the card that was stuck, else to the box, once
  // that model has made it usable.
  const resumed = useRef(returned);
  useEffect(() => {
    if (resumed.current === returned || !ready) return;
    resumed.current = returned;
    (retryButton.current ?? input.current)?.focus();
  }, [returned, ready]);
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
  // A card comes into view as a result does when it first shows something, and when what it
  // shows changes kind, as a plan becoming a deck.
  const cardShown = live?.card && cardStatus?.ready ? `${live.id}:${cardStatus.title}` : '';
  useEffect(() => {
    if (cardShown) setRevealed((count) => count + 1);
  }, [cardShown]);
  // So does the assistant's answer, and each list of changes that waits there.
  const answer = live?.card?.kind === 'assist' ? chat.states[live.id] : undefined;
  const answered =
    live && answer && (answer.phase === 'waiting' || answer.phase === 'done')
      ? `${live.id}:${answer.phase}:${answer.rounds.length}`
      : '';
  useEffect(() => {
    if (answered) setRevealed((count) => count + 1);
  }, [answered]);
  // What the live card has just said comes up above the box: a notice in its footer, such as a
  // failed write, or a request that has started or is stuck, even one sent from further up.
  const waits = busy === 'generating';
  const isStuck = Boolean(generationError || ppt.state.error);
  useEffect(() => {
    if (!cardNotice && !waits && !isStuck) return;
    const end = card.current?.querySelector('.action-footer') ?? card.current;
    if (!end) return;
    const bottom = end.getBoundingClientRect().bottom;
    const limit = input.current?.closest('form')?.getBoundingClientRect().top ?? innerHeight;
    if (bottom > limit) window.scrollBy({ top: bottom - limit });
  }, [cardNotice, waits, isStuck]);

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
      throw new ModelError(
        t('请先添加并选择一个模型配置。', 'Add and select a model first.'),
        'config',
      );
    if (!isDemoModel && sharedUnavailable)
      throw new ModelError(
        t(
          '请在模型设置中重新读取共享配置后再生成。',
          'Reload the shared configuration in Model Settings before generating.',
        ),
        'config',
      );
  }
  /** A run as it failed or was stopped, with the model it asked. */
  const failed = (error: unknown, stopped: boolean): RunFailure => ({
    error,
    stopped,
    model: isDemoModel ? undefined : model,
  });

  function releaseSnapshot() {
    void snapshot.current?.dispose?.().catch(() => {});
    snapshot.current = undefined;
  }

  /** The live run as it is once it is finished. */
  function finished(
    { id, messages, task, card }: Run,
    outcome: FrozenRun['outcome'] = written ? 'written' : copied ? 'copied' : 'unused',
  ): FrozenRun {
    const { output } = task;
    if (card) {
      const { title = '', text = '', written: done } = cardStatus ?? {};
      return {
        ...{ id, messages, output, text, result: text },
        title: cardTitle(title),
        outcome: done ? 'written' : 'unused',
        assist: Boolean(chat.turn(id)),
      };
    }
    return {
      ...{ id, messages, output, outcome },
      title: () => resultTitle(task, host),
      text: hasResult ? resultText(output, reviewed) : '',
      result: hasResult ? result : '',
      answer: isAnswer(task),
    };
  }
  /** Moves the live run into the finished ones and lets go of its selection. */
  function freezeLive(outcome?: FrozenRun['outcome']) {
    if (!live) return;
    const run = finished(live, outcome);
    setFrozen((list) => [...list, run]);
    releaseSnapshot();
  }

  /** What is kept of a request: what it said and showed, and what later ones are told of it. */
  function recordOf({
    id,
    messages: [first],
    title,
    outcome,
    text,
  }: FrozenRun): ReturnType<ToKeep['turn']> {
    const words = first.text || first.tag();
    const { files } = first;
    const [book, doc, deck] = [bookChat.states[id], docChat.states[id], deckChat.states[id]];
    const shown = book ? bookShown(book) : doc ? docShown(doc) : deck && deckShown(deck);
    if (shown)
      return {
        ...{ words, files, read: chat.label(id) || undefined },
        ...{ answer: keepAnswer(shown), past: chat.turn(id)!.past() },
      };
    // A tool's card is kept as its text, once it has one.
    if (!text) return undefined;
    return { words, files, card: { title: title(), outcome, text: text.slice(0, MOST_KEPT) } };
  }
  useKeeping(
    chats ? kept?.write : undefined,
    [
      ...frozen
        .filter((run) => !run.kept)
        .map((run) => ({
          id: run.id,
          state: chat.states[run.id] ?? run,
          turn: () => recordOf(run),
        })),
      ...(live
        ? [
            {
              id: live.id,
              state:
                chat.states[live.id] ??
                (live.card ? cardStatus : [hasResult, copied, written?.kind, result].join()),
              turn: () => recordOf(finished(live)),
            },
          ]
        : []),
    ],
    paneBusy,
  );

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
    setWritten(undefined);
    setCopied(false);
    setCardNotice(undefined);
    setEditingTurns([]);
    setEditing(false);
    setReportDraft(null);
    setTableDraft(null);
    setSlideDraft(null);
    setPendingCell(false);
    setDecisions({ result: '', rejected: NO_REJECTIONS });
    setMarkupView('markup');
    setOutline(undefined);
    setPreviousOutline(undefined);
    setOutlineOpen(false);
    dismissPlan();
    setCardStatus(undefined);
    ppt.reset();
  }

  /**
   * Reads what the request works on (the formula's target, pasted text, or the selection),
   * then runs it. `words` replaces the box's text, for 换成…, and `whole` makes a slide change
   * about the slide whatever is selected on it, for 改整页.
   */
  async function send(pinned?: {
    taskId?: string;
    language?: string;
    words?: string;
    whole?: boolean;
  }) {
    if (operation.current || !ready || switchingModel) return;
    const typed = pinned?.words === undefined;
    const words = (pinned?.words ?? text).trim();
    const choice = pinned?.taskId ?? action.id;
    if (choice === 'refine') {
      await refine(words, typed);
      return;
    }
    // 追问: the live answer's task again, sent with the earlier questions and answers.
    const followUp =
      choice === 'followup' && live && !live.card && hasResult && isAnswer(live.task)
        ? {
            task: tasks.find((item) => item.id === live.task.id) ?? live.task,
            history: nextHistory(live.history ?? [], {
              question: live.instruction,
              answer: reviewed,
            }),
          }
        : undefined;
    if (choice === 'followup' && !followUp) return;
    const chosen = followUp?.task ?? tasks.find((item) => item.id === choice);
    // 先列提纲 applies to a report pinned in the box.
    const outlining = choice === 'report' && outlineFirst && action.id === 'report';
    if (!chosen && !words) return;
    if (chosen?.needsInstruction && !words) return;
    if ((typed && text.length > MAX_INSTRUCTION_LENGTH) || pasteTooLong) return;
    if (chats && !chosen) {
      await startAssist(words, typed);
      return;
    }
    if (host === 'powerpoint') {
      if (!chosen) return;
      if (chosen.id === 'deck') startDeck(chosen, words, typed);
      else if (chosen.id === 'slides') await startSlides(chosen, words, typed, pinned?.whole);
      else if (chosen.id === 'redesign') await startRedesign(chosen, words, typed);
      else await startChart(chosen, words, typed);
      return;
    }
    // Excel's rules read only the words, so its task is known before reading.
    const routed =
      chosen ??
      (host === 'word'
        ? undefined
        : tasks.find(
            (item) =>
              item.id ===
              chooseTask(host, words, { selection: false, files: files.materials.length > 0 })
                .taskId,
          ));
    operation.current = true;
    setBusy('reading');
    setNotice(undefined);
    let generating: Run | undefined;
    try {
      const paste = pasted.trim() ? pasted : '';
      let runTask = routed;
      // 对话 never reads.
      const readsSelection = runTask?.id !== 'chat';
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
      } else if (!paste && readsSelection) {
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
        history: followUp?.history,
        messages: [
          {
            id,
            kind: 'request',
            text: words,
            // The task's label in the language it is shown in.
            tag: followUp
              ? () => t('追问', 'Follow up')
              : () =>
                  taskTag(
                    tasksFor(host, chats).find((item) => item.id === sent.id) ?? sent,
                    runLanguage,
                  ),
            context,
            files: runFiles.materials.length || undefined,
            detail: followUp && (() => historyLabel(followUp.history.length)),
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
    if (live?.card) {
      if (!cardStatus?.ready || !words) return;
      const id = ++ids.current;
      setLive({
        ...live,
        messages: [
          ...live.messages,
          { id, kind: 'refine', text: words, tag: () => t('修改结果', 'Refine') },
        ],
      });
      if (typed) setText('');
      setActionId('default');
      await cardHandle.current?.reply(words);
      return;
    }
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
      setStage('outline');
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
        setGenerationError({ failure: failed(error, controller.signal.aborted), outline: true });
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
      // An answer with nothing read goes on the general path: the guidance and the question.
      const general = isAnswer(run.task) && !run.source.trim();
      // A follow-up's earlier questions and answers go between the prompt and the request.
      const textMessages = general
        ? generalMessages(bridge.host, run.instruction, run.history)
        : withHistory(
            buildMessages(run.task, run.source, run.instruction, languageName(run.language)),
            run.history,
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
      setStage(refining ? 'refine' : 'result');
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
        : usePro
          ? await complete(model!, messages, controller.signal, undefined, 'presentation-pro')
          : await complete(model!, messages, controller.signal);
      if (controller.signal.aborted || disposed.current) return;
      // A model's table keeps its rows when a total or dropdown it proposed doesn't fit them.
      const kept = run.task.output === 'table' ? dropInvalidTableExtras(reply) : reply;
      if (isAnswer(run.task)) checkAnswer(kept);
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
      setWritten(undefined);
      setEditing(false);
      setReportDraft(null);
      setTableDraft(null);
      setSlideDraft(null);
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
          failure: failed(error, controller.signal.aborted),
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
      if (!disposed.current) finishWrite(kind, outcome);
    } catch (error) {
      // The card stays live, so the person can read the selection again and retry. New slides
      // may have been added before a failure: the person checks before trying again.
      if (!disposed.current)
        setCardNotice({
          intent: 'error',
          text: () =>
            `${officeError(error)}${
              kind === 'slides'
                ? t(
                    ' 如已出现部分新页面，请先检查并撤销，再重试。',
                    ' If any slides have already been added, check and undo those changes before trying again.',
                  )
                : ''
            }`,
        });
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
      finishWrite(writeKind, outcome);
    } catch (error) {
      if (!disposed.current) setWriteError(officeError(error));
    } finally {
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
  }

  /** After a write: the card's footer says what it did, and the selection is let go. */
  function finishWrite(kind: WriteKind, outcome: { warning?: string; done?: () => string } | void) {
    setWritten({ kind, done: outcome?.done });
    releaseSnapshot();
    setActionId('default');
    const warning = outcome?.warning;
    setCardNotice(warning ? { intent: 'warning', text: () => warning } : undefined);
    // The button pressed has gone: the keyboard goes on from the footer that had it.
    requestAnimationFrame(() => {
      if (!focusIsLost()) return;
      const footer = card.current?.querySelector<HTMLElement>('.action-footer');
      (footer ?? card.current)?.focus({ preventScroll: true });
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

  /** 放弃: the run stays in the thread as a summary, and the box is ready for the next request. */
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

  /** Opens More tools, on a page if given; focus goes to its heading. */
  function openMoreTools(page?: MoreToolsPage) {
    if (page) setMorePage(page);
    setMoreMounted(true);
    setMoreOpen(true);
    requestAnimationFrame(() => moreHeading.current?.focus());
  }

  /** ← 返回对话: More tools keeps its state; focus goes back to the box. */
  function closeMoreTools() {
    if (moreBusy) return;
    setMoreOpen(false);
    requestAnimationFrame(() => input.current?.focus());
  }

  /**
   * 数据图表: a card where the model recommends a chart from a table (P2-3), pasted or the first
   * in the reference files, or takes the figures from text: the request with what was added to
   * it, else the selected slides, which are read only then. Without figures, the message says
   * how to give some, and the model isn't asked. It may be sent without words.
   */
  async function startChart(task: TaskSpec, words: string, typed: boolean) {
    const written = (holds: (text: string) => boolean) =>
      writtenSource(words, pasted, files, holds);
    let data = chartSource(pasted, files) ?? written(hasFigures);
    if (!data) {
      operation.current = true;
      setBusy('reading');
      setNotice(undefined);
      try {
        data = await readSlideSource(presentation, words);
      } catch {
        // No slide to read. The message says what else gives a chart its figures.
      } finally {
        operation.current = false;
        if (!disposed.current) setBusy('');
      }
      if (disposed.current) return;
      data ??= written(mayHaveFigures);
    }
    const id = ++ids.current;
    const entry: ChartEntry | undefined = data && {
      words,
      source: data.source,
      pasted: data.pasted,
      text: data.text,
    };
    freezeLive();
    setLive({
      id,
      task,
      language: '',
      instruction: words,
      source: entry?.pasted ?? '',
      files,
      card: entry && { kind: 'chart', entry },
      messages: [
        {
          id,
          kind: 'request',
          text: words,
          tag: () => taskTag(tasksFor(host, chats).find((item) => item.id === task.id) ?? task, ''),
          detail: data?.label,
          error: data ? undefined : NO_CHART_DATA,
        },
      ],
    });
    clearResult();
    if (typed) setText('');
    setActionId('default');
    setNotice(undefined);
    setFilesOpen(false);
    setFilesError('');
  }

  /**
   * 修改选中的页: reads the slides on Send (the selected ones, or the whole deck when the words
   * ask) and opens a proposal card from them, with pasted text as one more source. With objects
   * selected on the slide it is about those, unless `whole`. A read that fails stays on the
   * message with 重试, and the model isn't asked.
   */
  async function startSlides(task: TaskSpec, words: string, typed: boolean, whole = false) {
    const paste = pasted.trim() ? pasted : '';
    operation.current = true;
    setBusy('reading');
    setNotice(undefined);
    let read: PresentationSnapshot | undefined;
    let error: string | undefined;
    try {
      read = await readSlides(presentation, words);
    } catch (failure) {
      error = officeError(failure);
    } finally {
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
    if (disposed.current) return;
    const slides = read;
    const objects = slides && !whole ? objectsToChange(slides, words) : undefined;
    const id = ++ids.current;
    const entry: SlidesEntry | undefined = slides && {
      words,
      snapshot: slides,
      ...(objects && { objects }),
      ...(paste ? { pasted: pastedSource(paste) } : {}),
    };
    freezeLive();
    setLive({
      id,
      task,
      language: '',
      instruction: words,
      source: paste,
      files,
      card: entry && { kind: 'slides', entry },
      messages: [
        {
          id,
          kind: 'request',
          text: words,
          tag: () => taskTag(tasksFor(host, chats).find((item) => item.id === task.id) ?? task, ''),
          context: paste ? { label: () => pastedLabel(paste), text: paste } : undefined,
          files: files.materials.length || undefined,
          detail: slides && (() => (objects ? objectsLabel(slides, objects) : slidesLabel(slides))),
          error,
        },
      ],
    });
    clearResult();
    if (typed) setText('');
    setActionId('default');
    setFilesOpen(false);
    setFilesError('');
  }

  /**
   * 重做选中的页: reads the slides on Send (the selected ones, or those the words name) and opens
   * a card that shows them made again. As for a change, a read that fails stays on the message.
   */
  async function startRedesign(task: TaskSpec, words: string, typed: boolean) {
    const paste = pasted.trim() ? pasted : '';
    operation.current = true;
    setBusy('reading');
    setNotice(undefined);
    let read: Awaited<ReturnType<typeof readRedesign>> | undefined;
    let error: string | undefined;
    try {
      read = await readRedesign(presentation, words, deckDesign.theme);
    } catch (failure) {
      error = officeError(failure);
    } finally {
      operation.current = false;
      if (!disposed.current) setBusy('');
    }
    if (disposed.current) return;
    const id = ++ids.current;
    const entry: RedesignEntry | undefined = read && {
      brief: words,
      count: read.redesign.count ?? 1,
      redesign: read.redesign,
      ...(paste ? { pasted: pastedSource(paste) } : {}),
    };
    freezeLive();
    setLive({
      id,
      task,
      language: '',
      instruction: words,
      source: paste,
      files,
      card: entry && { kind: 'redesign', entry },
      messages: [
        {
          id,
          kind: 'request',
          text: words,
          tag: () => taskTag(tasksFor(host, chats).find((item) => item.id === task.id) ?? task, ''),
          context: paste ? { label: () => pastedLabel(paste), text: paste } : undefined,
          files: files.materials.length || undefined,
          detail: read?.label,
          error,
        },
      ],
    });
    clearResult();
    if (typed) setText('');
    setActionId('default');
    setFilesOpen(false);
    setFilesError('');
  }

  /**
   * A request in the conversation: it goes to the assistant with the whole file, what is selected,
   * attached files, and the turns before it. What it does is shown under the message.
   */
  async function startAssist(words: string, typed: boolean) {
    if (!words || (typed && text.length > MAX_INSTRUCTION_LENGTH) || pasteTooLong) return;
    const paste = pasted.trim() ? pasted : '';
    const id = ++ids.current;
    const agreed = proposed && !paste && agreement(words);
    if (live && agreed) {
      setLive({
        ...live,
        messages: [...live.messages, { id, kind: 'refine', text: words, tag: () => '' }],
      });
      if (typed) setText('');
      if (agreed === 'yes') await applyProposal(live.id);
      else chat.turn(live.id)?.discard();
      return;
    }
    const context = paste
      ? { ...files, materials: [...files.materials, pastedSource(paste)] }
      : files;
    freezeLive();
    clearResult();
    const common = { words, automatic: editMode === 'auto', context };
    const asking =
      (demo: (shown: string) => string): BookRequest & DeckRequest =>
      (messages, signal, purpose) => {
        const { content } = messages[messages.length - 1];
        const shown = typeof content === 'string' ? content : JSON.stringify(content);
        return ppt.runtime.request(messages, signal, demo(shown), purpose ?? 'presentation-deck');
      };
    const turn =
      host === 'excel'
        ? bookChat.open(id, {
            ...common,
            onlySelected,
            request: asking((shown) => demoBookAnswer(words, shown)),
          })
        : host === 'word'
          ? docChat.open(id, {
              ...common,
              onlySelected,
              track: trackChanges,
              request: asking((shown) => demoDocAnswer(words, shown)),
            })
          : deckChat.open(id, {
              ...common,
              request: asking(() => demoAnswer(words, deckChat.turn(id)?.only)),
            });
    setLive({
      id,
      task: cardTask('assist'),
      language: '',
      instruction: words,
      source: paste,
      files,
      card: { kind: 'assist', entry: undefined },
      messages: [
        {
          id,
          kind: 'request',
          text: words,
          tag: () => '',
          context: paste ? { label: () => pastedLabel(paste), text: paste } : undefined,
          files: files.materials.length || undefined,
          detail: () => chat.label(id),
        },
      ],
    });
    if (typed) setText('');
    setActionId('default');
    setNotice(undefined);
    setPasted('');
    setPasteOpen(false);
    setFilesOpen(false);
    setFilesError('');
    if (!turn) return;
    await ppt.runtime.run(t('处理要求', 'Working on it'), (signal) => turn.run(signal), true);
    chat.replaced(id);
    planDeck(id);
  }

  /** In Ask first a whole deck goes on in the deck builder, under the same message. */
  function planDeck(id: number) {
    const task = deckChat.turn(id)?.task;
    if (!task) return;
    setLive((run) =>
      run?.id === id
        ? {
            ...run,
            task: cardTask('deck'),
            card: {
              kind: 'deck',
              entry: {
                ...task,
                ...(run.source ? { pasted: pastedSource(run.source) } : {}),
              } satisfies DeckEntry,
            },
          }
        : run,
    );
  }

  /** Applies the changes that are ticked. */
  async function applyProposal(id: number) {
    const turn: DeckTurn | BookTurn | DocTurn | undefined = chat.turn(id);
    if (!turn) return;
    await ppt.runtime.run(
      t('应用改动', 'Applying'),
      // 重试 after it failed halfway goes on from what is done.
      (signal) => (turn.state.proposal ? turn.apply(turn.chosen, signal) : turn.run(signal)),
      true,
    );
  }

  /**
   * 做一份 PPT: a card that plans the deck from the words, with the page count read from them
   * (P2-1), the attached files, and pasted text as one more source.
   */
  function startDeck(task: TaskSpec, words: string, typed: boolean) {
    const count = slideCount(words);
    const paste = pasted.trim() ? pasted : '';
    const entry: DeckEntry = {
      brief: words,
      count,
      ...(paste ? { pasted: pastedSource(paste) } : {}),
    };
    const id = ++ids.current;
    freezeLive();
    setLive({
      id,
      task,
      language: '',
      instruction: words,
      source: paste,
      files,
      card: { kind: 'deck', entry },
      messages: [
        {
          id,
          kind: 'request',
          text: words,
          tag: () => taskTag(tasksFor(host, chats).find((item) => item.id === task.id) ?? task, ''),
          context: paste ? { label: () => pastedLabel(paste), text: paste } : undefined,
          files: files.materials.length || undefined,
          detail: () => t(`${count} 页`, englishCount(count, 'slide')),
        },
      ],
    });
    clearResult();
    if (typed) setText('');
    setActionId('default');
    setNotice(undefined);
    setFilesOpen(false);
    setFilesError('');
  }

  /**
   * 在工作副本中继续编辑: the deck as a working copy in More tools › 工作副本. It runs inside
   * the card's write, so a copy that fails to open says so on the card.
   */
  async function editGenerated(file: File, pageIndex: number) {
    const copy = await openWorkingPresentation(file, file.name);
    copy.startSlideId = copy.initial.slides[pageIndex]?.id;
    setGeneratedCopy({ id: ++ids.current, copy });
    openMoreTools('copy');
  }

  /** Puts words into the box, with their blank selected to be typed over. */
  function fill(words: string) {
    // The words have to be there before they can be selected.
    flushSync(() => setText(words));
    input.current?.focus();
    input.current?.setSelectionRange(...blankIn(words));
  }
  function start({ taskId, send: now, language, words }: Start) {
    // PowerPoint's say what to do in words of their own.
    if (words !== undefined) {
      input.current?.focus();
      if (now) void send({ taskId: 'auto', words });
      else fill(words);
      return;
    }
    if (now) {
      // The starters give way to the conversation: focus goes to the box, as after Send.
      input.current?.focus();
      void send({ taskId, language });
      return;
    }
    setActionId(taskId);
    input.current?.focus();
  }

  /** Lets go of the conversation in the pane. */
  function clearThread() {
    releaseSnapshot();
    setFrozen([]);
    setLive(undefined);
    setBefore(undefined);
    clearResult();
    chat.reset();
    setActionId('default');
    // A fresh start: reference files would otherwise make every Auto request a report.
    setFiles(NO_FILES);
    setLibrary(NO_LIBRARY);
    closeFiles();
  }
  function newConversation() {
    if (operation.current) return;
    clearThread();
    kept?.begin();
    // From More tools, back to the fresh conversation.
    if (moreOpen) {
      setMoreOpen(false);
      requestAnimationFrame(() => input.current?.focus());
    } else input.current?.focus();
  }

  // A conversation from before comes back: by itself when the pane opens, or from the list.
  const resuming = kept?.resumed;
  useEffect(() => {
    if (!resuming || !chats || operation.current) return;
    const { conversation, used, here, asked } = resuming;
    // What has been said since the pane opened isn't replaced.
    if (!asked && (frozen.length || live)) return;
    if (asked) {
      clearThread();
      setMoreOpen(false);
    }
    if (!conversation) return;
    kept.goOn(conversation.id);
    const { turns, name } = conversation;
    setFrozen(turns.map((turn) => runOf(turn, ++ids.current)));
    chat.resume(turns.flatMap(({ past }) => (past ? [{ ...past, before: true }] : [])));
    setBefore({ used, name: here ? undefined : name, all: false });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [resuming?.key]);
  // Its end is what matters: it is where the box is.
  useEffect(() => {
    if (before) window.scrollTo({ top: document.documentElement.scrollHeight });
  }, [before?.used]);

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
  // Requests that were saved to be used again, the latest first, and the star that does it.
  const saved = chats && kept ? [...kept.list.requests].reverse() : [];
  const savedAs = (words: string) => saved.find((one) => one.words.trim() === words.trim());
  const star =
    chats && kept
      ? {
          isSaved: (words: string) => Boolean(savedAs(words)),
          onToggle: (words: string) => {
            const own = savedAs(words);
            void (
              own
                ? kept.forget(own.id)
                : kept.save({ id: crypto.randomUUID(), name: nameFor(words), words })
            ).catch(() =>
              setNotice({
                text: t('没有保存，请重试。', 'That wasn’t saved. Try again.'),
                error: true,
              }),
            );
          },
        }
      : undefined;
  const headerEnd = (
    <>
      {conversation && (
        <IconButton
          size="compact"
          label={t('新对话', 'New conversation')}
          icon={<ChatAdd size={20} />}
          disabled={paneBusy}
          onClick={newConversation}
        />
      )}
      <ModelMenu
        models={models}
        modelId={modelId}
        onChooseModel={(id) => void chooseModel(id)}
        onSettings={() => onSettings()}
        disabled={paneBusy}
      />
    </>
  );
  const title = <span className="assistant-title">{t('三桥 AI', 'TrioBridge AI')}</span>;
  const pasteEntry: MenuEntry = {
    kind: 'item',
    id: 'paste',
    label: t('粘贴文字', 'Paste text'),
    icon: <FileText size={16} />,
    onSelect: () => {
      setPasteOpen(true);
      requestAnimationFrame(() => pasteInput.current?.focus());
    },
  };
  const filesEntry: MenuEntry = {
    kind: 'item',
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
  };
  /** What a request can be kept to, by the names it has in this app. */
  const selectedOnly = !chats
    ? undefined
    : host === 'excel'
      ? {
          label: t('只看选中的单元格', 'Selected cells only'),
          description: t(
            '只把选中的单元格发给模型，也只改它们。',
            'Sends the model nothing but the selected cells, and changes only those.',
          ),
          leave: t('看整个工作簿', 'Use the whole workbook'),
        }
      : host === 'word'
        ? {
            label: t('只看选中的文字', 'Selected text only'),
            description: t(
              '只把选中的文字发给模型，也只改它们。',
              'Sends the model nothing but the selected text, and changes only that.',
            ),
            leave: t('看整篇文档', 'Use the whole document'),
          }
        : undefined;
  const plusEntries: MenuEntry[] = chats
    ? [
        filesEntry,
        pasteEntry,
        ...(selectedOnly
          ? [
              {
                kind: 'checkbox' as const,
                id: 'only',
                label: selectedOnly.label,
                description: selectedOnly.description,
                checked: onlySelected,
                disabled: active,
                onSelect: () => setOnlySelected(!onlySelected),
              },
            ]
          : []),
        ...(host === 'word'
          ? [
              {
                kind: 'checkbox' as const,
                id: 'track',
                label: t('用修订标出改动', 'Track changes'),
                description: t(
                  '改动写成 Word 的修订，可以逐处接受或拒绝。',
                  'Writes changes as Word’s tracked changes, to accept or reject one by one.',
                ),
                checked: trackChanges,
                disabled: active,
                onSelect: () => setTrackChanges(!trackChanges),
              },
            ]
          : []),
        ...(saved.length ? [{ kind: 'separator' as const, id: 'saved' }] : []),
        ...saved.slice(0, MOST_SAVED).map((request): MenuEntry => ({
          kind: 'item',
          id: request.id,
          label: request.name,
          icon: <Star size={16} />,
          onSelect: () => {
            const before = text.trimEnd();
            fill(before ? `${before}\n${request.words}` : request.words);
          },
        })),
        { kind: 'separator', id: 'tools' },
        ...tasks.map((tool): MenuEntry => ({
          kind: 'item',
          id: tool.id,
          label: tool.needsInstruction ? `${tool.label}…` : tool.label,
          icon: TOOL_ICONS[tool.id],
          onSelect: () => {
            setActionId(tool.id);
            requestAnimationFrame(() => input.current?.focus());
          },
        })),
        ...(host === 'powerpoint'
          ? [
              { kind: 'separator' as const, id: 'settings' },
              ...(proAvailable
                ? [
                    {
                      kind: 'checkbox' as const,
                      id: 'pro',
                      label: t('使用 GPT-6 Pro 推理', 'Use GPT-6 Pro reasoning'),
                      description: t(
                        '适用于复杂的生成和改稿。开启后，模型请求可能耗时更长、使用更多 API 额度。',
                        'For complex drafts and revisions. Model requests may take longer and use more API tokens.',
                      ),
                      checked: usePro,
                      disabled: active,
                      onSelect: () => setProProfile(usePro ? undefined : modelStamp),
                    },
                  ]
                : []),
              {
                kind: 'item' as const,
                id: 'more',
                label: t('更多工具…', 'More tools…'),
                icon: <PanelsTopLeft size={16} />,
                disabled: active,
                onSelect: () => openMoreTools(),
              },
            ]
          : []),
      ]
    : [pasteEntry, ...(host === 'word' ? [filesEntry] : [])];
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
        placeholder={
          selectedOnly && !pinnedTask
            ? t('粘贴要参考的文字或表格。', 'Paste text or a table to work from.')
            : t(
                '粘贴要处理的文字；有内容时不读取选区。',
                'Paste text to work on. While it has text, the selection is not read.',
              )
        }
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
  const takesFiles = host === 'word' || chats;
  const referencePanel = takesFiles && filesOpen && (
    <div ref={filesPanel} id={filesPanelId} className="assistant-panel assistant-files">
      <MaterialsPicker
        purpose={
          selectedOnly && !pinnedTask
            ? host === 'word'
              ? 'document'
              : 'workbook'
            : host === 'word'
              ? 'report'
              : 'deck'
        }
        sendButton="send"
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
  // The files chip: how many go with the next report or deck, and the panel to change them.
  const filesChip = takesFiles && (filesOpen || files.materials.length > 0) && (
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
  // Pro, while on: every PowerPoint request uses it, until it is turned off here or in "+".
  const proChip = usePro && (
    <span className="assistant-chip assistant-chip--setting">
      <Sparkles size={16} />
      <span>{t('GPT-6 Pro 推理', 'GPT-6 Pro reasoning')}</span>
      <IconButton
        size="compact"
        label={t('关闭 GPT-6 Pro 推理', 'Turn off GPT-6 Pro reasoning')}
        icon={<X size={14} />}
        disabled={active}
        onClick={() => {
          setProProfile(undefined);
          input.current?.focus();
        }}
      />
    </span>
  );
  // Only what is selected, while on: every request keeps to it until it is turned off.
  const onlyChip = onlySelected && selectedOnly && (
    <span className="assistant-chip assistant-chip--setting">
      <ShieldCheck size={16} />
      <span>{selectedOnly.label}</span>
      <IconButton
        size="compact"
        label={selectedOnly.leave}
        icon={<X size={14} />}
        disabled={active}
        onClick={() => {
          setOnlySelected(false);
          input.current?.focus();
        }}
      />
    </span>
  );
  // Send goes to the assistant. This says when it goes elsewhere: to a tool chosen in "+", or to
  // the card above, which takes replies until it is written or let go.
  const elsewhere = !chats
    ? undefined
    : pinnedTask
      ? {
          icon: TOOL_ICONS[pinnedTask.id],
          label: pinnedTask.label,
          leave: t(`不用「${pinnedTask.label}」`, `Don’t use ${pinnedTask.label}`),
        }
      : action.id === 'refine'
        ? {
            icon: <Pencil size={16} />,
            label: t('修改上面的结果', 'Refine the result above'),
            leave: t('不改它，发新要求', 'Leave it and send a new request'),
          }
        : undefined;
  const targetChip = elsewhere && (
    <span className="assistant-chip assistant-chip--setting">
      {elsewhere.icon}
      <span>{elsewhere.label}</span>
      <IconButton
        size="compact"
        label={elsewhere.leave}
        icon={<X size={14} />}
        disabled={active}
        onClick={() => {
          setActionId(pinnedTask ? 'default' : 'auto');
          input.current?.focus();
        }}
      />
    </span>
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
  /** Why the live card is stuck, and the way out: its model's key or settings, or another try. */
  const stuck = (failure: RunFailure, onRetry?: () => void): FailureNoteProps => ({
    failure,
    model: isDemoModel ? undefined : model,
    onRetry,
    retryDisabled: active || !ready,
    onSettings,
    retryRef: retryButton,
  });
  const textFailure = generationError && stuck(generationError.failure, () => void retry());
  const modelName = isDemoModel ? t('演示模型', 'Demo model') : (model?.name ?? '');
  const textWaiting =
    busy === 'generating' && task
      ? { label: waitingLabel(task, stage), model: modelName }
      : undefined;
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
      // Until there is a report, the outline is the card, and ends as every card does.
      footer={
        hasResult
          ? undefined
          : {
              waiting: textWaiting,
              failure: textFailure && <FailureNote {...textFailure} inFooter />,
              onDiscard: discard,
              discardDisabled: active,
            }
      }
    />
  );
  const showCard =
    Boolean(live) &&
    !live?.card &&
    (busy === 'generating' || hasResult || Boolean(generationError) || Boolean(outline));
  // After a write the selection is let go: an edit then offers what still works without it.
  const options = live && writeOptions(live.task, bridge, snapshot.current, live.formulaTarget);
  const chips = task && hasResult ? chipsFor(task.id, bridge.host) : [];
  // A change moves and rewords what a slide has. What it can't do, new layouts can.
  const offerRedesign =
    slidesEntry?.snapshot.scope === 'selected' &&
    slidesEntry.snapshot.slides.length <= REDESIGN_LIMITS.slides &&
    Boolean(cardStatus?.ready || cardStatus?.written);
  // A selection can be left from before: the same words, for the whole slide.
  const offerSlide =
    Boolean(slidesEntry?.objects) && Boolean(cardStatus?.ready || cardStatus?.written);
  const denseSlides = slides?.flatMap((slide, index) =>
    slide.bullets.join('').length > DENSE_SLIDE ? [index + 1] : [],
  );
  const resultChecks = [
    ...figureNotes(figureCheck, keepsFigures),
    Boolean(denseSlides?.length) && (
      <MessageBar key="dense" intent="warning">
        {t(
          `第 ${denseSlides!.join('、')} 页文字较多，自动适配可能缩小字号。建议拆分页面或精简要点后创建。`,
          `Text is dense on slides ${denseSlides!.join(', ')}. Split the slides or shorten the bullets to avoid small text.`,
        )}
      </MessageBar>
    ),
    formatError && (
      <MessageBar key="format" intent="warning">
        {uiMessage(formatError)}
      </MessageBar>
    ),
  ].filter(Boolean);
  const structuredEditing = Boolean(reportDraft || tableDraft || slideDraft);
  function toggleStructuredEditor() {
    if (structuredEditing) {
      setReportDraft(null);
      setTableDraft(null);
      setSlideDraft(null);
    } else {
      setReportDraft(report || null);
      setTableDraft(table || null);
      setSlideDraft(slides || null);
    }
  }
  const editControls = task && (
    <div className="result-edit-controls">
      {/* One button for both, so the keyboard keeps its place as Edit becomes Done. */}
      <Button
        variant="subtle"
        size="compact"
        className={editing ? undefined : 'ui-icon-button'}
        aria-label={editing ? undefined : t('编辑', 'Edit')}
        title={editing ? undefined : t('编辑', 'Edit')}
        icon={editing ? <Check size={16} /> : <Pencil size={16} />}
        disabled={active || pendingCell}
        onClick={() => {
          if (!editing) {
            editOriginal.current = { text: result, written };
            setReportDraft(report || null);
            setTableDraft(table || null);
            setSlideDraft(slides || null);
          }
          setEditing(!editing);
        }}
      >
        {editing && t('完成编辑', 'Done')}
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
            setSlideDraft(null);
          }}
        >
          {t('取消本轮编辑', 'Cancel')}
        </Button>
      )}
      {editing && structured(task.output) && (
        <Button
          variant="subtle"
          size="compact"
          disabled={active || pendingCell || (!structuredEditing && !report && !table && !slides)}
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
          setWritten(undefined);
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
          setWritten(undefined);
        }}
      />
    ) : task.output === 'outline' && slideDraft ? (
      <OutlineEditor
        slides={slideDraft}
        disabled={active}
        onChange={(next) => {
          setSlideDraft(next);
          setResult(JSON.stringify({ slides: next }, null, 2));
          setWritten(undefined);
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
            setWritten(undefined);
          }}
        />
      </label>
    )
  ) : showMarkup && markup ? (
    <MarkupView markup={markup} rejected={rejected} onDecide={decide} />
  ) : undefined;
  const redoEntries: MenuEntry[] =
    live && !chats
      ? tasks
          .filter((item) => item.id !== live.task.id)
          .map((item) => ({
            kind: 'item' as const,
            id: item.id,
            label: t(`换成 ${item.label}`, `Redo as ${item.label}`),
            onSelect: () => redo(item.id),
          }))
      : [];

  /** The assistant's answer under a message, live or earlier in the conversation. */
  const answerTo = (id: number) => {
    const now = live?.id === id && live.card?.kind === 'assist';
    const [deck, book, doc] = [deckChat.states[id], bookChat.states[id], docChat.states[id]];
    const state = deck ?? book ?? doc;
    if (!state) return null;
    const label = deck
      ? deckPhase(deck, deckChat.turn(id)?.deck)
      : book
        ? bookPhase(book)
        : docPhase(doc);
    const common = {
      panelRef: now ? card : undefined,
      busy: active,
      waiting:
        now && ppt.state.label
          ? {
              label: ppt.state.cancellable ? label : t(`正在${ppt.state.label}`, ppt.state.label),
              model: ['thinking', 'planning', 'building'].includes(state.phase)
                ? modelName
                : undefined,
            }
          : undefined,
      failure:
        now && ppt.state.error ? stuck(ppt.state.error.failure, ppt.state.error.retry) : undefined,
      onLeave: (ids: string[]) => chat.turn(id)?.leave(ids),
      onApply: () => void applyProposal(id),
      onDiscard: () => chat.turn(id)?.discard(),
      onAlways: () => {
        setEditMode('auto');
        chat.turn(id)?.dontAsk();
      },
      onUndo: chat.undoable(id)
        ? () => void ppt.runtime.run(t('撤销改动', 'Undoing'), () => chat.turn(id)!.undo())
        : undefined,
    };
    if (book) {
      const turn = bookChat.turn(id)!;
      return (
        <BookAnswer
          {...common}
          state={book}
          cellsIn={(words) => turn.cellsIn(words)}
          onGoTo={(area) =>
            void turn
              .show(area)
              .catch((error) => setNotice({ text: officeError(error), error: true }))
          }
        />
      );
    }
    if (doc) {
      const turn = docChat.turn(id)!;
      const orSay = (shown: Promise<void>) =>
        void shown.catch((error) => setNotice({ text: officeError(error), error: true }));
      return (
        <DocAnswer
          {...common}
          state={doc}
          onGoTo={(place, text) => orSay(turn.show(place, text))}
          onGoToChange={(change, round) => orSay(turn.showChange(change, round))}
          onAccept={
            turn.canAccept
              ? () => void ppt.runtime.run(t('接受修订', 'Accepting'), () => turn.accept())
              : undefined
          }
        />
      );
    }
    const goTo = presentation?.focus;
    return (
      <DeckAnswer
        {...common}
        state={deck}
        onGoTo={goTo && ((slideId) => void goTo(slideId).catch(() => {}))}
      />
    );
  };

  /** The card around a deck, slide change or chart: its state from the box's runs. */
  const pptFrame: CardFrame = (parts) =>
    live?.card &&
    live.card.kind !== 'assist' && (
      <PptCard
        {...parts}
        panelRef={card}
        title={cardStatus?.title ?? startTitle(live.card.kind)}
        count={cardStatus?.count}
        undo={undoHint(bridge.mode === 'demo')}
        waiting={
          ppt.state.label
            ? {
                // A step's name is a verb phrase in Chinese and already "-ing" in English.
                label: t(`正在${ppt.state.label}`, ppt.state.label),
                model: ppt.state.cancellable ? modelName : undefined,
              }
            : undefined
        }
        failure={ppt.state.error && stuck(ppt.state.error.failure, ppt.state.error.retry)}
        notice={ppt.state.notice}
        onDismissNotice={ppt.dismissNotice}
        onDiscard={discard}
        discardDisabled={active}
      />
    );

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
      <section
        className="assistant"
        aria-label={t('助手', 'Assistant')}
        data-wide={live?.card && cardStatus?.wide ? '' : undefined}
        hidden={moreOpen}
      >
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
          <div className="demo-strip">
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
            {onDemoScenarioChange && (
              <label className="demo-scenario">
                {t('示例文档', 'Sample document')}
                <select
                  disabled={active}
                  value={
                    host === 'powerpoint' || demoScenario !== 'objects' ? demoScenario : 'basic'
                  }
                  title={t(
                    '切换示例会重置当前演示工作稿。',
                    'Switching examples resets the current demo draft.',
                  )}
                  onChange={(event) => onDemoScenarioChange(event.target.value as DemoScenario)}
                >
                  <option value="basic">{t('基础示例', 'Basic example')}</option>
                  <option value="complex">{t('复杂文档示例', 'Complex example')}</option>
                  {host === 'powerpoint' && (
                    <option value="objects">
                      {t('选中三个文本框', 'Three text boxes selected')}
                    </option>
                  )}
                </select>
              </label>
            )}
            {demoScenario === 'complex' && (
              <p className="demo-note demo-note--sample">
                {getComplexSamples().descriptions[bridge.host]}
              </p>
            )}
          </div>
        )}
        {conversation ? (
          <div
            className="assistant-thread"
            role="log"
            aria-live="polite"
            aria-label={t('对话记录', 'Conversation')}
          >
            {before && hidden > 0 && (
              <button
                type="button"
                className="text-button assistant-earlier-more"
                onClick={() => setBefore({ ...before, all: true })}
              >
                {t(
                  `显示更早的 ${hidden} 次要求`,
                  `Show ${englishCount(hidden, 'earlier request')}`,
                )}
              </button>
            )}
            {frozen.slice(hidden).map((run) => (
              <div key={run.id} className="assistant-run assistant-run--frozen">
                <RunMessages messages={run.messages} star={star} />
                {run.assist && answerTo(run.id)}
                {run.kept?.answer && (
                  <KeptAnswer
                    host={host}
                    answer={run.kept.answer}
                    stopped={run.kept.past?.stopped}
                  />
                )}
                {run.result &&
                  (run.answer ? <FrozenAnswer run={run} /> : <FrozenSummary run={run} />)}
                {before && run === lastKept && <EarlierEnd {...before} changed={changedBefore} />}
              </div>
            ))}
            {live && (
              <div className="assistant-run">
                <RunMessages
                  messages={live.messages}
                  star={star}
                  redo={redoEntries.length ? { entries: redoEntries, disabled: active } : undefined}
                  // Stopped before the model, by what it couldn't read: nothing else re-sends it.
                  retry={
                    !showCard && live.messages[0]?.error
                      ? { onRetry: resend, disabled: active }
                      : undefined
                  }
                />
                {answerTo(live.id)}
                {deckEntry && (
                  <DeckGenerator
                    key={live.id}
                    {...ppt.runtime}
                    variant="card"
                    entry={deckEntry}
                    design={deckDesign}
                    onDesignChange={setDeckDesign}
                    handle={cardHandle}
                    onStatus={setCardStatus}
                    onEditCopy={editGenerated}
                    frame={pptFrame}
                  />
                )}
                {redesignEntry && (
                  <DeckGenerator
                    key={live.id}
                    {...ppt.runtime}
                    variant="card"
                    entry={redesignEntry}
                    handle={cardHandle}
                    onStatus={setCardStatus}
                    onEditCopy={editGenerated}
                    frame={pptFrame}
                  />
                )}
                {slidesEntry && (
                  <PresentationEdit
                    key={live.id}
                    {...ppt.runtime}
                    variant="card"
                    entry={slidesEntry}
                    handle={cardHandle}
                    onStatus={setCardStatus}
                    frame={pptFrame}
                  />
                )}
                {chartEntry && (
                  <DataChart
                    key={live.id}
                    {...ppt.runtime}
                    variant="card"
                    entry={chartEntry}
                    handle={cardHandle}
                    onStatus={setCardStatus}
                    frame={pptFrame}
                  />
                )}
                {showCard && task && (
                  <ResultCard
                    panelRef={card}
                    task={task}
                    host={bridge.host}
                    text={reviewed}
                    report={report}
                    table={table}
                    slides={slides}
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
                        : resultCount(task, { slides, report, table }, result)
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
                        </div>
                      )
                    }
                    note={markupReason && <p className="markup-reason">{markupReason}</p>}
                    editControls={editControls}
                    status={formatError ? t('待修正', 'Needs correction') : undefined}
                    provenance={
                      resultModel === 'demo'
                        ? t('固定演示样例 · 未调用 AI', 'Fixed demo result · No AI call')
                        : resultModel?.label
                    }
                    waiting={textWaiting}
                    failure={textFailure}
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
                        written: written && {
                          text: writtenText(written, { target: live.formulaTarget, slides }),
                          undo: undoHint(bridge.mode === 'demo', written.kind),
                        },
                        structured: structured(task.output),
                        writeDisabled: active || pendingCell || Boolean(formatError) || allRejected,
                        copyDisabled: active || pendingCell || Boolean(formatError),
                        discardDisabled: active,
                        onWrite: (kind, trigger, choice) => void apply(kind, trigger, choice),
                        onCopy: () => void copy(),
                        onDownload: download,
                        onDiscard: discard,
                        toggleRef: writeMenu,
                        notes:
                          options.primary?.kind === 'slides'
                            ? [
                                t(
                                  '创建的是基础文字页，添加在演示文稿末尾，可在 PowerPoint 中排版。',
                                  'Creates basic text slides at the end of the presentation. Format them in PowerPoint.',
                                ),
                              ]
                            : undefined,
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
                {(chips.length > 0 || offerSlide || offerRedesign) && (
                  <div
                    ref={chipRow}
                    className="assistant-chips"
                    role="group"
                    aria-label={t('快速修改', 'Quick refinements')}
                  >
                    {chips.map((chip) => (
                      <Chip
                        key={chip.label}
                        label={chip.label}
                        disabled={active || !ready || pendingCell}
                        onClick={() => void send({ taskId: 'refine', words: chip.text })}
                      />
                    ))}
                    {offerSlide && live && (
                      <Chip
                        label={t('改整页', 'Change the whole slide')}
                        disabled={active || !ready}
                        onClick={() =>
                          void send({ taskId: 'slides', words: live.instruction, whole: true })
                        }
                      />
                    )}
                    {offerRedesign && (
                      <Chip
                        label={t('用新版式重做', 'Redesign with new layouts')}
                        disabled={active || !ready}
                        onClick={() => redo('redesign')}
                      />
                    )}
                  </div>
                )}
              </div>
            )}
          </div>
        ) : ready ? (
          <Starters
            host={host}
            chats={chats}
            language={uiLanguage}
            saved={saved.slice(0, MOST_SAVED)}
            onStart={start}
            disabled={active}
          />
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
            <Button variant="primary" onClick={() => onSettings()}>
              {sharedUnavailable || profiles.profiles.length
                ? t('模型设置', 'Model settings')
                : t('添加模型', 'Add a model')}
            </Button>
          </div>
        )}
        {!moreOpen && after}
        <Composer
          value={text}
          onChange={setText}
          {...(chats
            ? {
                actionName: t('修改方式', 'Changes'),
                action: editModes().find(({ id }) => id === editMode)!,
                actions: editModes(),
                onAction: (id: string) => setEditMode(id as EditMode),
              }
            : { action, actions, onAction: setActionId })}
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
          attachments={
            (targetChip || onlyChip || filesChip || proChip) && (
              <>
                {targetChip}
                {onlyChip}
                {filesChip}
                {proChip}
              </>
            )
          }
          extra={outlineToggle}
          inputRef={input}
          started={conversation}
        />
      </section>
      {moreMounted && (
        <MoreTools
          open={moreOpen}
          busy={moreBusy}
          headingRef={moreHeading}
          context={files}
          library={library}
          onContextChange={setFiles}
          onLibraryChange={setLibrary}
          usePro={usePro}
          bridge={bridge}
          model={model}
          demoModel={isDemoModel}
          sharedUnavailable={sharedUnavailable}
          onBack={closeMoreTools}
          onBusyChange={setMoreBusy}
          page={morePage}
          onPageChange={setMorePage}
          generated={generatedCopy}
        />
      )}
      {moreOpen && after}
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
