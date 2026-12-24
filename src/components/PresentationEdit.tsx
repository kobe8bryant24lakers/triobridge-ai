import {
  englishCount,
  type CardHandle,
  type CardStatus,
  type Variant,
} from './presentation-runtime';
import { t } from '../i18n';
import {
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
  type Ref,
} from 'react';
import { ArrowDown, ArrowUp, Download, RefreshCw, Sparkles } from '../ui/icons';
import type {
  AppliedEdit,
  EditProposal,
  PresentationAccess,
  PresentationSnapshot,
} from '../presentation/types';
import {
  alignProposal,
  editMessages,
  inspectSlides,
  originalValue,
  PATCH_LABELS,
  replaceProposal,
  styleProposal,
  UnsupportedEditError,
  validateEdit,
  type EditPart,
} from '../presentation/editing';
import {
  editParts,
  joinReadings,
  onSlides,
  partOf,
  readEdit,
  type EditReading,
  type Omitted,
} from '../presentation/edit-reading';
import { actionKey, mergeProposals } from '../presentation/page-edits';
import {
  localBackgroundRequest,
  parseBackgroundClauses,
  proposedSnapshot,
} from '../presentation/slide-tools';
import { PptxWorkingCopy } from '../presentation/pptx-editor';
import { base64 } from '../presentation/package-xml';
import { useBackgroundPictures } from './SlideBackground';
import { GeometryComparison, PageChange, SlideTools } from './SlideTools';
import {
  ChangeValue,
  editOutcome,
  OmittedNotes,
  OutcomeNotes,
  type EditOutcome,
} from './EditOutcome';
import { downloadBlob } from '../presentation/render';
import type { PresentationRuntime } from './presentation-runtime';
import {
  appendEditingTurn,
  buildEditingFollowUp,
  type EditingTurn,
} from '../core/editing-conversation';
import { EditingConversation } from './EditingConversation';
import { ExistingSlideTextEditor } from './ExistingSlideTextEditor';
import { objectsToChange } from '../presentation/selected-objects';
import { ThemeDesigner, themeSamples } from './ThemeDesigner';
import { DEFAULT_THEME, slideThemeEdits } from '../presentation/design-themes';
import { optimizeLayout, swapPictureColumns } from '../presentation/layout-optimization';
import { MessageBar } from '../ui/MessageBar';
import { InsertBar, type InsertBarProps } from './presentation/InsertBar';
import { plainFrame, type CardFrame } from './presentation/card-frame';
import { ToolSheet } from './presentation/ToolSheet';

export interface WorkingPresentation {
  file: PptxWorkingCopy;
  name: string;
  id: string;
  initial: PresentationSnapshot;
  startSlideId?: string;
}

export async function openWorkingPresentation(
  blob: Blob,
  name: string,
): Promise<WorkingPresentation> {
  const file = new PptxWorkingCopy(new Uint8Array(await blob.arrayBuffer()));
  return {
    file,
    initial: await file.read(),
    id: crypto.randomUUID(),
    name: name.replace(/\.pptx$/i, ''),
  };
}

/** What a change, a slide edit or a new order is known by, across one Apply and the next. */
const changeKey = ({ slideId, shapeId }: { slideId: string; shapeId: string }) =>
  `${slideId}/${shapeId}`;
const ORDER = 'order';
const keysOf = ({ changes, actions = [], slideOrder }: EditProposal) => [
  ...changes.map(changeKey),
  ...actions.map(actionKey),
  ...(slideOrder ? [ORDER] : []),
];

/** The fixed answer of the demo model: a shorter first title, or the selected objects in blue. */
function demoEdit({ slides: [first] }: PresentationSnapshot, only?: string[]) {
  if (only)
    return JSON.stringify({
      summary: t(
        '固定演示：把选中的对象改为蓝底白字。真实模型会按你的要求修改它们。',
        'This demo gives the selected objects a blue fill and white text. A connected model follows your instructions.',
      ),
      changes: only.map((shapeId) => ({
        slideId: first.id,
        shapeId,
        fillColor: DEFAULT_THEME.accent,
        fontColor: '#FFFFFF',
      })),
    });
  const title = first.shapes.find((s) => s.role === 'title') || first.shapes.find((s) => s.text);
  return JSON.stringify({
    summary: t(
      '固定演示：修改首个标题，体验改动预览与应用。真实模型会依据你的要求和素材生成方案。',
      'This demo changes the first title. A connected model can use your instructions and sources to propose edits.',
    ),
    changes: title
      ? [
          {
            slideId: first.id,
            shapeId: title.id,
            text: t(`${title.text} · 精简版`, `${title.text} · Short version`),
          },
        ]
      : [],
  });
}

export function PresentationEdit({
  context,
  access: host,
  busy,
  run,
  request,
  notify,
  modelStamp,
  demo,
  initialCopy,
  sources,
  variant = 'page',
  entry,
  handle,
  onStatus,
  frame = plainFrame,
  target = 'open',
}: PresentationRuntime & {
  initialCopy?: WorkingPresentation;
  /** The sources picker, shown in the inputs before the slide range. */
  sources?: ReactNode;
  /** A card in the thread: proposes from `entry`, takes replies through `handle`, no form. */
  variant?: Variant;
  /** The sent request, the slides read for it on Send, and the selected objects it is about. */
  entry?: { words: string; snapshot: PresentationSnapshot; objects?: string[] };
  handle?: Ref<CardHandle>;
  onStatus?: (status: CardStatus) => void;
  /** Puts a card's parts in the card around it. */
  frame?: CardFrame;
  /**
   * On a page, what it edits: the open presentation (More tools › 页面工具), or working copies
   * only, opened from a PPTX or the open deck, or given as `initialCopy` (› 工作副本).
   */
  target?: 'open' | 'copy';
}) {
  const card = variant === 'card';
  const editHeading = useRef<HTMLHeadingElement>(null);
  // The workflow's top: the slide tools, then the inputs under their heading.
  const flowTop = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (initialCopy) {
      editHeading.current?.focus({ preventScroll: true });
      flowTop.current?.scrollIntoView?.({ block: 'start' });
    }
  }, [initialCopy]);
  // 返回检查 returns focus to the button that opened the confirmation.
  const applyFrom = useRef<HTMLElement | null>(null);
  const localPictures = useBackgroundPictures(run);
  const visualContext = localPictures.withPictures(context);
  const [working, setWorking] = useState<WorkingPresentation | undefined>(initialCopy);
  const [layoutOpen, setLayoutOpen] = useState(false),
    [layoutTarget, setLayoutTarget] = useState('all'),
    [layoutAction, setLayoutAction] = useState('align');
  const access: PresentationAccess | undefined =
    working?.file || (target === 'copy' ? undefined : host);
  // 工作副本 before a copy is open: only the ways to open one.
  const waiting = target === 'copy' && !working;
  const [themeUndo, setThemeUndo] = useState<{
    previous: NonNullable<typeof working>;
    applied: PresentationSnapshot;
  }>();
  async function showDesignedCopy(copy: NonNullable<typeof working>) {
    const fresh = await copy.file.read();
    setWorking(copy);
    setSnapshot(fresh);
    explicitlyRead.current = fresh;
    setScope('all');
    setNeedsRead(false);
    setConfirmed(false);
    setPlanStamp('');
    setOutcome(undefined);
    setProposal(undefined);
    setThumbnail('');
    setTurns([]);
    setFollowUp('');
    setInitialInstruction('');
    return fresh;
  }
  const [actionSelection, setActionSelection] = useState<Set<number>>(new Set());
  // A card starts from the slides read on Send: that read is explicit, so it may be sent.
  const [scope, setScope] = useState<'selected' | 'all'>(
      entry?.snapshot.scope ?? (access?.capabilities.selected ? 'selected' : 'all'),
    ),
    [snapshot, setSnapshot] = useState<PresentationSnapshot | undefined>(
      initialCopy?.initial ?? entry?.snapshot,
    );
  const explicitlyRead = useRef<PresentationSnapshot | undefined>(
    initialCopy?.initial ?? entry?.snapshot,
  );
  const [readVersion, setReadVersion] = useState(0);
  const readKey = working?.id || `host-${readVersion}`;
  const [brief, setBrief] = useState(entry?.words ?? ''),
    [proposal, setProposal] = useState<EditProposal>(),
    [chosen, setChosen] = useState<Set<number>>(new Set()),
    [includeOrder, setIncludeOrder] = useState(true);
  const [planStamp, setPlanStamp] = useState(''),
    [needsRead, setNeedsRead] = useState(false),
    [confirmed, setConfirmed] = useState(false),
    [showAll, setShowAll] = useState(false);
  const [find, setFind] = useState(''),
    [replacement, setReplacement] = useState(''),
    [font, setFont] = useState(''),
    [accent, setAccent] = useState(DEFAULT_THEME.accent),
    [thumbnail, setThumbnail] = useState('');
  const [turns, setTurns] = useState<EditingTurn[]>([]),
    [followUp, setFollowUp] = useState(''),
    [initialInstruction, setInitialInstruction] = useState('');
  // What a card applied, for its summary, and what the last Apply didn't do as asked.
  const [applied, setApplied] = useState<{ count: number; summary: string }>(),
    [outcome, setOutcome] = useState<EditOutcome>();
  // The changes a card has applied so far, and what the reply asked for that can't be made.
  const [made, setMade] = useState<ReadonlySet<string>>(new Set()),
    [omitted, setOmitted] = useState<Omitted[]>([]);
  // Only the selected objects may change: on a card as its message says, on a page while its box
  // is ticked. `outside` counts what the reply had for anything else.
  const [onlySelected, setOnlySelected] = useState(true),
    [outside, setOutside] = useState<number>();
  const selectedObjects = card ? entry?.objects : snapshot && objectsToChange(snapshot);
  const only = card || onlySelected ? selectedObjects : undefined;
  const fingerprint = JSON.stringify([
    brief,
    context.materials.map((m) => [m.id, m.name, m.text, m.tables, m.image?.modelData]),
    context.includeImages,
    modelStamp,
  ]);
  const outdated =
    needsRead ||
    Boolean(snapshot && scope !== snapshot.scope) ||
    // Once applied, the changes stand: other files or another model don't unmake them.
    Boolean(!applied && planStamp && planStamp !== fingerprint);
  function selectedPlan(): EditProposal {
    return {
      summary: proposal?.summary || '',
      changes: proposal?.changes.filter((_, i) => chosen.has(i)) || [],
      ...(proposal?.actions?.length
        ? { actions: proposal.actions.filter((_, i) => actionSelection.has(i)) }
        : {}),
      ...(includeOrder && proposal?.slideOrder ? { slideOrder: proposal.slideOrder } : {}),
    };
  }
  // The slides as they are by now: as they were read, with what a card has applied since.
  const currentView = useMemo(
    () =>
      snapshot && proposal && made.size
        ? proposedSnapshot(snapshot, {
            summary: '',
            changes: proposal.changes.filter((change) => made.has(changeKey(change))),
            actions: proposal.actions?.filter((action) => made.has(actionKey(action))),
          })
        : snapshot,
    [snapshot, proposal, made],
  );
  const draftView = useMemo(
    () =>
      currentView && proposal && !outdated
        ? proposedSnapshot(currentView, selectedPlan())
        : currentView,
    [currentView, proposal, chosen, actionSelection, includeOrder, outdated],
  );
  const [combined, setCombined] = useState(false);
  const reviewHeading = useRef<HTMLHeadingElement>(null);
  useEffect(() => {
    if (!card && proposal && window.matchMedia?.('(max-width: 900px)').matches) {
      reviewHeading.current?.focus({ preventScroll: true });
      reviewHeading.current?.scrollIntoView?.({ block: 'start' });
    }
  }, [proposal]);
  function preview(
    plan: EditProposal,
    stamp = '',
    combined = false,
    { omitted: left, outside: others }: Omit<EditReading, 'proposal'> = { omitted: [] },
  ) {
    setCombined(combined);
    setOutcome(undefined);
    setOmitted(left);
    setOutside(others);
    setProposal(plan);
    setChosen(new Set(plan.changes.map((_, i) => i)));
    setActionSelection(new Set(plan.actions?.map((_, i) => i) || []));
    setIncludeOrder(true);
    setConfirmed(false);
    setPlanStamp(stamp);
    setShowAll(false);
    if (!plan.changes.length && !plan.actions?.length && !plan.slideOrder)
      // A card shows the summary itself.
      notify(
        t('没有需要应用的改动。', 'No changes to apply.') +
          (card ? '' : t(plan.summary, ` ${plan.summary}`)),
      );
  }
  /**
   * Asks the model about slides: once, or part by part when they are too many for one request.
   * `finished` outlives a failed run, so 重试 goes on from the part that failed.
   */
  async function askInParts(
    parts: PresentationSnapshot[],
    finished: EditReading[],
    ask: (part: PresentationSnapshot, note?: EditPart) => Promise<string>,
    signal: AbortSignal,
    progress?: (label: string) => void,
  ): Promise<EditReading | undefined> {
    for (let at = finished.length; at < parts.length; at++) {
      const part = parts[at];
      const several = parts.length > 1;
      if (several) {
        const { slides, slideIds } = part;
        const [from, to] = [slides[0].index + 1, slides[slides.length - 1].index + 1];
        progress?.(
          t(
            `处理第 ${from === to ? from : `${from}–${to}`} 页（共 ${slideIds.length} 页）`,
            `Working on ${from === to ? `slide ${from}` : `slides ${from}–${to}`} of ${slideIds.length}`,
          ),
        );
      }
      const raw = await ask(part, several ? partOf(part, finished[0]?.proposal) : undefined);
      if (signal.aborted) return;
      finished.push(readEdit(raw, part, only));
    }
    return joinReadings(finished);
  }
  async function read() {
    await run(
      t('读取现有页面与对象', 'Reading slides and objects'),
      async (signal) => {
        if (!access)
          throw new Error(
            t(
              '当前宿主未提供页面读取，请在 PowerPoint 插件中操作。',
              'Slide reading is unavailable here. Open the workbench in PowerPoint.',
            ),
          );
        setConfirmed(false);
        setNeedsRead(true);
        const value = await access.read(scope);
        if (signal.aborted) return;
        const sameLocalPreview =
          !needsRead &&
          explicitlyRead.current?.scope === 'selected' &&
          scope === 'all' &&
          snapshot?.scope === 'all' &&
          access.sameDocument?.(snapshot, value) !== false &&
          JSON.stringify(snapshot) === JSON.stringify(value);
        explicitlyRead.current = value;
        setSnapshot(value);
        setNeedsRead(false);
        if (sameLocalPreview) {
          notify(
            t(
              '已读取整稿，可继续调整当前方案。',
              'Entire deck read. You can continue refining the current proposal.',
            ),
          );
          return;
        }
        setReadVersion((version) => version + 1);
        setLayoutTarget('all');
        setLayoutOpen(false);
        const objects = value.slides.reduce((total, slide) => total + slide.shapes.length, 0);
        setOutcome(undefined);
        setProposal(undefined);
        setThumbnail('');
        setConfirmed(false);
        setTurns([]);
        setFollowUp('');
        setInitialInstruction('');
        notify(
          t(
            `已读取 ${value.slides.length} 页、${objects} 个对象。`,
            `Read ${englishCount(value.slides.length, 'slide')} and ${englishCount(objects, 'object')}.`,
          ),
        );
      },
      true,
    );
  }
  async function openCopy(file?: File) {
    await run(
      t('打开 PPTX 工作副本', 'Opening PPTX working copy'),
      async (signal) => {
        const blob = file || (await host?.backup());
        if (!blob) throw Error(t('请选择一个 PPTX 文件。', 'Select a PPTX file.'));
        const copy = await openWorkingPresentation(
          blob,
          file?.name || t('当前演示稿', 'Presentation'),
        );
        const snap = copy.initial;
        if (signal.aborted) return;
        setLayoutTarget('all');
        setLayoutOpen(false);
        setWorking(copy);
        setScope('all');
        explicitlyRead.current = snap;
        setSnapshot(snap);
        setOutcome(undefined);
        setProposal(undefined);
        setNeedsRead(false);
        setConfirmed(false);
        setPlanStamp('');
        setThumbnail('');
        setFollowUp('');
        setTurns([]);
        notify(
          t(
            '工作副本已打开。确认改动后可下载或在 PowerPoint 中打开。',
            'Working copy opened. Confirm changes to download or open it in PowerPoint.',
          ),
        );
      },
      true,
    );
  }
  async function exportCopy(open: boolean) {
    if (!working) return;
    await run(t('导出工作副本', 'Exporting working copy'), async () => {
      const blob = await working.file.backup();
      if (open && host) await host.create(base64(new Uint8Array(await blob.arrayBuffer())));
      else downloadBlob(blob, working.name + t('-已编辑.pptx', '-edited.pptx'));
    });
  }
  async function comment(
    slide: PresentationSnapshot['slides'][number],
    instruction: string,
    shapeId?: string,
  ) {
    if (!snapshot) return;
    const target = {
      ...snapshot,
      slides: [{ ...slide, shapes: slide.shapes.filter((s) => !shapeId || s.id === shapeId) }],
    };
    await run(
      t('按批注生成方案', 'Preparing comment edit'),
      async (signal) => {
        const local = localBackgroundRequest(instruction, target);
        const reading = local
          ? { proposal: local, omitted: [] }
          : readEdit(
              await request(
                editMessages(context, target, instruction),
                signal,
                JSON.stringify({
                  summary: t(
                    '请连接模型以处理此条批注。',
                    'Connect a model to interpret this comment.',
                  ),
                  changes: [],
                }),
              ),
              target,
            );
        if (!signal.aborted)
          preview(
            validateEdit(
              mergeProposals(
                outdated ? { summary: '', changes: [] } : selectedPlan(),
                reading.proposal,
              ),
              snapshot,
            ),
            fingerprint,
            false,
            reading,
          );
      },
      true,
    );
  }
  async function generate() {
    if (!snapshot) return;
    const finished: EditReading[] = [];
    await run(
      t('生成已有页面的编辑方案', 'Generating a slide edit proposal'),
      async (signal, progress) => {
        // A background, with objects selected, is theirs and not the page's.
        const clauses = only ? undefined : parseBackgroundClauses(brief);
        const needsAll =
          clauses &&
          snapshot.scope === 'selected' &&
          snapshot.slides.length !== snapshot.slideIds.length &&
          /(?:整[份稿套个]|全[稿部]|所有页|第\s*\d+|entire|whole|all slides|slides?\s+\d+)/i.test(
            brief,
          );
        // Only fully recognized local background commands can widen the host read.
        let target = explicitlyRead.current || snapshot;
        if (clauses) {
          target = needsAll && access ? await access.read('all') : snapshot;
          if (access?.sameDocument?.(snapshot, target) === false) {
            setNeedsRead(true);
            setConfirmed(false);
            // A card has no Read button: Send reads the slides.
            throw Error(
              card
                ? t(
                    '当前演示稿已切换。请重新选中页面后再发送。',
                    'The active presentation changed. Select the slides again and send.',
                  )
                : t(
                    '当前演示稿已切换，请重新读取要编辑的页面。',
                    'The active presentation changed. Read the slides you want to edit.',
                  ),
            );
          }
        }
        if (signal.aborted) return;
        const local = clauses && localBackgroundRequest(brief, target, clauses);
        const reading = local
          ? { proposal: local, omitted: [] }
          : await askInParts(
              editParts(context, target, brief),
              finished,
              (part, note) =>
                request(
                  editMessages(context, part, brief, note, only),
                  signal,
                  demoEdit(part, only),
                ),
              signal,
              progress,
            );
        if (signal.aborted || !reading) return;
        const result = reading.proposal;
        if (target !== snapshot) {
          setScope(target.scope);
          setSnapshot(target);
          setNeedsRead(false);
        }
        preview(result, fingerprint, false, reading);
        setTurns([{ instruction: brief, result: JSON.stringify(result) }]);
        setInitialInstruction(brief);
        setFollowUp('');
      },
      true,
    );
  }
  async function quick(action: () => EditProposal, onStaged?: () => void) {
    await run(t('准备改动预览', 'Preparing change preview'), async () => {
      const next = action();
      const base = outdated ? { summary: '', changes: [] } : selectedPlan();
      const result = validateEdit(mergeProposals(base, next), snapshot!);
      const hasPendingEdits = Boolean(
        base.changes.length || base.actions?.length || base.slideOrder,
      );
      preview(result, hasPendingEdits ? planStamp : '', hasPendingEdits);
      onStaged?.();
      setInitialInstruction(result.summary);
      setTurns([{ instruction: result.summary, result: JSON.stringify(result) }]);
      setFollowUp('');
    });
  }
  async function refine(words = followUp) {
    const instruction = words.trim();
    if (!snapshot || !proposal || outdated || busy || !instruction) return;
    const finished: EditReading[] = [];
    await run(
      t('根据对话调整修改方案', 'Refining the edit proposal'),
      async (signal, progress) => {
        // Revisions remain a complete proposal against the original read snapshot.
        // Unchecked changes are absent from the current draft sent to the model.
        const plan = selectedPlan();
        const current = JSON.stringify(plan);
        const direct = only
          ? undefined
          : localBackgroundRequest(instruction, draftView || snapshot);
        if (!direct && explicitlyRead.current?.scope === 'selected' && snapshot.scope === 'all')
          throw Error(
            card
              ? t(
                  '跨页背景已在本机预览。要让模型编辑整稿，请在缩略图中选中全部页面，将「修改结果」切换为「修改选中的页」后再发送。',
                  'The cross-slide background preview was prepared locally. To let the model edit the whole deck, select every slide in the thumbnail pane, switch from Refine to Change selected slides, and send again.',
                )
              : t(
                  '跨页背景已在本机预览。要让模型继续编辑整稿，请点击「重新读取页面」，然后再次发送修改要求。',
                  'The cross-slide background preview was prepared locally. Choose Read slides again to share the entire deck with the model, then resend your request.',
                ),
          );
        const parts = direct ? [] : editParts(context, snapshot, initialInstruction);
        const reading = direct
          ? { proposal: validateEdit(mergeProposals(plan, direct), snapshot), omitted: [] }
          : await askInParts(
              parts,
              finished,
              (part, note) => {
                // In parts, each has its own changes. The earlier turns were about all of them.
                const draft = note ? JSON.stringify(onSlides(plan, part.slides)) : current;
                return request(
                  buildEditingFollowUp(
                    editMessages(context, part, initialInstruction, note, only),
                    note ? [] : turns,
                    draft,
                    instruction,
                  ),
                  signal,
                  draft,
                );
              },
              signal,
              progress,
            );
        if (signal.aborted || !reading) return;
        const result = reading.proposal;
        preview(result, fingerprint, false, reading);
        setTurns((previous) =>
          appendEditingTurn(previous, current, instruction, JSON.stringify(result)),
        );
        setFollowUp('');
        notify(
          demo
            ? t(
                '固定演示保留当前方案；连接真实模型后可按对话调整。',
                'The demo keeps the current proposal. Connect a model to refine it through conversation.',
              )
            : t(
                '已更新修改方案，请检查后确认应用。',
                'Edit proposal updated. Review it before confirming changes.',
              ),
        );
      },
      true,
    );
  }
  /** After a write on a page: it goes on from the slides as they are now, and the changes left
      unticked stay in the preview. */
  function finishWrite(plan: EditProposal, result: AppliedEdit) {
    const fresh = result.snapshot;
    setOutcome(editOutcome(snapshot!, plan, result));
    setOmitted([]);
    // Only an explicit read authorizes sending this scope to the model. A local
    // cross-slide command may have read a wider range solely for its preview.
    const ready = !!fresh && fresh.scope === explicitlyRead.current?.scope;
    explicitlyRead.current = ready ? fresh : undefined;
    if (fresh) setSnapshot(fresh);
    setNeedsRead(!ready);
    const rest = ready && proposal ? leftUnticked(proposal, fresh!) : undefined;
    setProposal(rest);
    setChosen(new Set());
    setActionSelection(new Set());
    setIncludeOrder(false);
    setCombined(false);
    setConfirmed(false);
    setPlanStamp('');
    setThumbnail('');
    setTurns([]);
    setFollowUp('');
    setInitialInstruction('');
    return ready;
  }
  /** The changes of a proposal that weren't chosen, for the slides as they are after the others. */
  function leftUnticked(all: EditProposal, now: PresentationSnapshot): EditProposal | undefined {
    const done = new Set(keysOf(selectedPlan()));
    const actions = all.actions?.filter((action) => !done.has(actionKey(action)));
    const rest: EditProposal = {
      summary: all.summary,
      changes: all.changes.filter((change) => !done.has(changeKey(change))),
      ...(actions?.length ? { actions } : {}),
      ...(all.slideOrder && !done.has(ORDER) ? { slideOrder: all.slideOrder } : {}),
    };
    if (!keysOf(rest).length) return undefined;
    try {
      const checked = validateEdit(rest, now);
      return keysOf(checked).length ? checked : undefined;
    } catch {
      // A slide they were for is gone.
      return undefined;
    }
  }
  /** After a write from a card: it keeps the slides and the changes as they were, with nothing
      ticked, so that any of them can be applied, and after an undo applied again. */
  function finishCard(plan: EditProposal, result: AppliedEdit, count: number) {
    setOutcome(editOutcome(snapshot!, plan, result));
    const out = new Set(
      result.left.map(({ slideId, shapeId }) =>
        shapeId
          ? changeKey({ slideId, shapeId })
          : actionKey({ kind: 'background', slideId, fill: { kind: 'master' } }),
      ),
    );
    setMade((before) => new Set([...before, ...keysOf(plan).filter((key) => !out.has(key))]));
    setChosen(new Set());
    setActionSelection(new Set());
    setIncludeOrder(false);
    setOmitted([]);
    setApplied({ count: count - result.left.length, summary: proposal!.summary });
  }
  async function apply() {
    if (!snapshot || !proposal || !access || outdated) return;
    const count = selectedCount;
    await run(t('应用并核对页面改动', 'Applying and verifying slide edits'), async () => {
      const selected = validateEdit(selectedPlan(), snapshot);
      setConfirmed(false);
      const images = Object.fromEntries(
        visualContext.materials.filter((m) => m.image).map((m) => [m.id, m.image!.data]),
      );
      let result: AppliedEdit;
      try {
        result = await access.apply(snapshot, selected, images);
      } catch (error) {
        // Keep a proposal of which nothing was written, so that edits can be omitted or refined.
        // A stale snapshot or a possibly partial write still requires a fresh read.
        if (!(error instanceof UnsupportedEditError)) setNeedsRead(true);
        throw error;
      }
      if (card) {
        finishCard(selected, result, count);
        return;
      }
      const ready = finishWrite(selected, result);
      notify(
        ready
          ? t(
              '改动已应用。可在已更新的页面上继续编辑。',
              'Changes applied. Continue editing the updated slides.',
            )
          : t(
              '改动已应用。请重新读取要继续编辑的页面。',
              'Changes applied. Read the slides you want to edit next.',
            ),
      );
    });
  }
  const objectCount =
    snapshot?.slides.reduce((total, slide) => total + slide.shapes.length, 0) ?? 0;
  const selectedCount =
      chosen.size + actionSelection.size + (includeOrder && proposal?.slideOrder ? 1 : 0),
    findings = snapshot ? inspectSlides(snapshot) : [];
  const selected = selectedPlan(),
    affected = new Set([...selected.changes, ...(selected.actions || [])].map((c) => c.slideId));
  if (selected.slideOrder)
    snapshot?.slides.forEach((s, i) => {
      if (selected.slideOrder![i] !== s.id) affected.add(s.id);
    });
  const ranges: string[] = [];
  const numbers = snapshot?.slides.filter((s) => affected.has(s.id)).map((s) => s.index + 1) || [];
  for (let i = 0; i < numbers.length; i++) {
    const start = numbers[i];
    while (i + 1 < numbers.length && numbers[i + 1] === numbers[i] + 1) i++;
    ranges.push(start === numbers[i] ? String(start) : start + '–' + numbers[i]);
  }
  // English names one slide in the singular: "on slide 1", "on slides 1–3".
  const slideWord = numbers.length === 1 ? 'slide' : 'slides';
  const changesStructure = Boolean(
    selected.slideOrder ||
    selected.actions?.some((action) => action.kind === 'insert' || action.kind === 'split'),
  );
  // A card asks only before changing the deck's structure (decision P2-2).
  const confirmApply = changesStructure || (!card && !working && affected.size > 1);
  // A card proposes from the request it was sent with, once, and opens as its wait.
  const started = useRef(false);
  useLayoutEffect(() => {
    if (!card || !entry || started.current) return;
    started.current = true;
    void generate();
  }, []);
  useImperativeHandle(handle, () => ({ reply: (words: string) => refine(words) }));
  const proposed = proposal
    ? proposal.changes.length + (proposal.actions?.length ?? 0) + (proposal.slideOrder ? 1 : 0)
    : 0;
  const status: CardStatus | undefined = card
    ? {
        // Once applied, the next request is a new one, and reads the slides again.
        ready: Boolean(proposal && snapshot && !outdated && !applied),
        written: Boolean(applied),
        title: t('幻灯片修改', 'Slide changes'),
        count: applied
          ? t(`${applied.count} 项改动`, englishCount(applied.count, 'change'))
          : proposal
            ? t(`${proposed} 项改动`, englishCount(proposed, 'change'))
            : undefined,
        text: applied?.summary ?? proposal?.summary ?? '',
      }
    : undefined;
  const statusKey = JSON.stringify(status);
  useEffect(() => {
    if (status) onStatus?.(status);
  }, [statusKey]);
  // Applying the proposal: the page's pinned bar, or the card's footer.
  const backup = !working &&
    access?.capabilities.backup && {
      label: t('下载原稿备份', 'Download original backup'),
      icon: <Download size={16} />,
      disabled: busy,
      onClick: () =>
        void run(t('导出原稿备份', 'Exporting a backup'), async () => {
          downloadBlob(
            await access.backup(),
            t('TrioBridge-原稿备份.pptx', 'TrioBridge-Original.pptx'),
          );
          notify(
            t(
              '已请求下载原稿备份，请确认文件已保存。',
              'The backup download was requested. Check that the file was saved.',
            ),
          );
        }),
    };
  const applying: InsertBarProps | undefined =
    proposal &&
    snapshot &&
    // A proposal without changes is an answer: its summary says why.
    keysOf(proposal).length > 0
      ? {
          label: t('应用改动', 'Apply changes'),
          note:
            selectedCount > 0 &&
            (working
              ? t(
                  `应用到工作副本「${working.name}.pptx」的第 ${ranges.join('、')} 页。`,
                  `Apply to ${slideWord} ${ranges.join(', ')} in the working copy “${working.name}.pptx”.`,
                )
              : t(
                  `应用到当前 PowerPoint 演示稿的第 ${ranges.join('、')} 页。`,
                  `Apply to ${slideWord} ${ranges.join(', ')} in the open PowerPoint presentation.`,
                )),
          // A card keeps one row of buttons: the backup is behind the main one's arrow.
          secondary: (!card && backup) || undefined,
          alternatives:
            card && backup
              ? [
                  {
                    kind: 'item',
                    id: 'backup',
                    label: backup.label,
                    icon: backup.icon,
                    disabled: backup.disabled,
                    onSelect: backup.onClick,
                  },
                ]
              : undefined,
          menuLabel: t('更多操作', 'More actions'),
          primary: {
            label: t(
              `应用所选 ${selectedCount} 项改动`,
              `Apply ${englishCount(selectedCount, 'selected change')}`,
            ),
            disabled: busy || confirmed || outdated || selectedCount === 0,
            onClick: (event) => {
              if (confirmApply) {
                applyFrom.current = event.currentTarget;
                setConfirmed(true);
              } else void apply();
            },
          },
          children: confirmed && !outdated && (
            <div className="ppt-confirm">
              <p>
                {actionSelection.size
                  ? t(
                      `确认应用所选 ${selectedCount} 项改动？${working ? '结果保存在工作副本中。' : '将写入当前演示稿。'}`,
                      `Apply ${englishCount(selectedCount, 'selected edit')} to the ${working ? 'working copy' : 'open presentation'}?`,
                    )
                  : t(
                      `确认修改 ${snapshot.scope === 'all' ? '整稿' : '选中页'}范围内的 ${chosen.size} 个对象${includeOrder && proposal.slideOrder ? '及页序' : ''}？应用前会再次核对页面和内容。`,
                      `Apply changes to ${englishCount(chosen.size, 'object')} in ${snapshot.scope === 'all' ? 'the entire deck' : 'the selected slides'}${includeOrder && proposal.slideOrder ? ' and change the slide order' : ''}? The slides and content will be checked again.`,
                    )}
              </p>
              <div className="button-row">
                <button className="primary" disabled={busy} onClick={() => void apply()}>
                  {t('确认应用改动', 'Confirm changes')}
                </button>
                <button
                  className="secondary"
                  disabled={busy}
                  onClick={() => {
                    setConfirmed(false);
                    requestAnimationFrame(() => applyFrom.current?.focus());
                  }}
                >
                  {t('返回检查', 'Back to review')}
                </button>
              </div>
            </div>
          ),
        }
      : undefined;
  const bar: InsertBarProps | undefined =
    applied && !selectedCount
      ? {
          label: t('应用改动', 'Apply changes'),
          written: t(
            `已应用 ${applied.count} 项改动`,
            `${englishCount(applied.count, 'change')} applied`,
          ),
        }
      : applying;
  /** On a change that was applied: it can be ticked and applied again. */
  const done = (key: string) =>
    made.has(key) && (
      <>
        {' '}
        <span className="change-done">{t('已应用', 'Applied')}</span>
      </>
    );
  const changeList = proposal && snapshot && (
    <>
      {outdated && (
        <MessageBar intent="warning">
          {card
            ? // A refused or failed Apply leaves the proposal; the next Send reads the slides.
              needsRead
              ? t(
                  '方案已过期。请重新选中页面后再发送。',
                  'This proposal is out of date. Select the slides again and send.',
                )
              : t(
                  '方案已过期：文件或模型已变化。请重新发送修改要求。',
                  'This proposal is out of date: the files or the model changed. Send your request again.',
                )
            : t(
                '方案已过期或已尝试写入。请重新读取页面并生成方案，避免重复覆盖。',
                'This proposal is stale or a write was attempted. Read the slides again and generate a new proposal.',
              )}
        </MessageBar>
      )}
      {currentView && draftView && !outdated && (
        <GeometryComparison
          original={currentView}
          preview={draftView}
          proposal={proposal}
          image={(id) =>
            working?.file.image(id) || visualContext.materials.find((m) => m.id === id)?.image?.data
          }
        />
      )}
      {proposal.changes.length > 0 && (
        <label className="checkbox-label">
          <input
            type="checkbox"
            disabled={busy || outdated}
            checked={chosen.size === proposal.changes.length}
            onChange={(e) => {
              setChosen(e.target.checked ? new Set(proposal.changes.map((_, i) => i)) : new Set());
              setConfirmed(false);
            }}
          />
          {t('选择全部对象改动', 'Select all changes')}
        </label>
      )}
      {proposal.actions?.length ? (
        <div className="change-list">
          <label className="checkbox-label">
            <input
              type="checkbox"
              aria-label={t('选择全部页面操作', 'Select all slide edits')}
              disabled={busy || outdated}
              checked={actionSelection.size === proposal.actions.length}
              onChange={(e) => {
                setActionSelection(
                  e.target.checked ? new Set(proposal.actions!.map((_, i) => i)) : new Set(),
                );
                setConfirmed(false);
              }}
            />
            {t('选择全部页面操作', 'Select all slide edits')}
          </label>
          {proposal.actions.map((a, i) => {
            const sl = snapshot.slides.find((s) => s.id === a.slideId)!;
            const labels = {
              background: t('页面背景', 'Background'),
              chart: t('刷新图表', 'Chart data'),
              insert: t('在此页后插入', 'Insert after slide'),
              split: t('拆分正文', 'Split body'),
            };
            return (
              <article className="change-row" key={i}>
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={actionSelection.has(i)}
                    disabled={busy || outdated}
                    onChange={(e) => {
                      const next = new Set(actionSelection);
                      if (e.target.checked) next.add(i);
                      else next.delete(i);
                      setActionSelection(next);
                      setConfirmed(false);
                    }}
                  />
                  <strong>
                    {t('第 ' + (sl.index + 1) + ' 页', 'Slide ' + (sl.index + 1))} ·{' '}
                    {labels[a.kind]}
                  </strong>
                  {done(actionKey(a))}
                </label>
                <PageChange
                  size={snapshot.size}
                  current={draftView?.slides.find((s) => s.id === sl.id)}
                  action={a}
                  slide={sl}
                  slides={snapshot.slides}
                  image={(id) =>
                    visualContext.materials.find((m) => m.id === id)?.image?.data ||
                    working?.file.image(id)
                  }
                />
              </article>
            );
          })}
        </div>
      ) : null}
      <div className="change-list">
        {proposal.changes.slice(0, showAll ? undefined : 50).map((patch, i) => {
          const slide = snapshot.slides.find((s) => s.id === patch.slideId)!,
            shape = slide.shapes.find((s) => s.id === patch.shapeId)!;
          return (
            <article className="change-row" key={`${patch.slideId}/${patch.shapeId}`}>
              <label className="checkbox-label">
                <input
                  type="checkbox"
                  checked={chosen.has(i)}
                  disabled={busy || outdated}
                  onChange={(e) => {
                    const next = new Set(chosen);
                    if (e.target.checked) next.add(i);
                    else next.delete(i);
                    setChosen(next);
                    setConfirmed(false);
                  }}
                />
                <strong>
                  {t('第 ', 'Slide ')}
                  {slide.index + 1}
                  {t(' 页 · ', ' · ')}
                  {shape.name || shape.id}
                </strong>
                {done(changeKey(patch))}
              </label>
              <dl>
                {Object.keys(PATCH_LABELS)
                  .filter((k) => Object.prototype.hasOwnProperty.call(patch, k))
                  .map((key) => (
                    <div key={key} className={key === 'text' ? undefined : 'change-value'}>
                      <dt>{PATCH_LABELS[key]}</dt>
                      <dd>
                        <span className="change-before">
                          <ChangeValue
                            value={originalValue(shape, key)}
                            empty={
                              key === 'fillColor' || key === 'lineColor'
                                ? t('其他样式', 'Other')
                                : t('混合样式', 'Mixed formatting')
                            }
                          />
                        </span>
                        <span className="change-after">
                          <ChangeValue
                            value={(patch as unknown as Record<string, unknown>)[key]}
                            empty={t('（清空）', '(clear)')}
                          />
                        </span>
                      </dd>
                    </div>
                  ))}
              </dl>
            </article>
          );
        })}
      </div>
      {!showAll && proposal.changes.length > 50 && (
        <button className="text-button" onClick={() => setShowAll(true)}>
          {t('显示其余 ', 'Show ')}
          {proposal.changes.length - 50}
          {t(' 个改动', ' more changes')}
        </button>
      )}
      {proposal.slideOrder && (
        <label className="checkbox-label">
          <input
            type="checkbox"
            checked={includeOrder}
            disabled={busy || outdated}
            onChange={(e) => {
              setIncludeOrder(e.target.checked);
              setConfirmed(false);
            }}
          />
          <span>
            {t('调整页序：', 'New slide order: ')}
            {proposal.slideOrder
              .map((id) =>
                t(
                  `原第 ${snapshot.slides.find((s) => s.id === id)!.index + 1} 页`,
                  `Original slide ${snapshot.slides.find((s) => s.id === id)!.index + 1}`,
                ),
              )
              .join(' → ')}
          </span>
          {done(ORDER)}
        </label>
      )}
    </>
  );
  // Of a card's changes, those no Apply has made yet.
  const remaining = proposal ? keysOf(proposal).filter((key) => !made.has(key)).length : 0;
  const flow = (
    <div className="ppt-flow" ref={flowTop}>
      {!card && snapshot && (
        <div className="ppt-toolbar" role="group" aria-label={t('页面工具', 'Slide tools')}>
          {draftView && (
            <ExistingSlideTextEditor
              key={'text-' + readKey}
              initialSlide={initialCopy?.startSlideId}
              source={snapshot}
              preview={draftView}
              disabled={busy || needsRead || scope !== snapshot.scope}
              stage={quick}
            />
          )}
          {(working || access?.capabilities.backgrounds) && (
            <ThemeDesigner
              key={readKey}
              kind={working ? 'copy' : 'host'}
              snapshot={snapshot}
              runtime={{ busy, run, request, notify, demo }}
              disabled={
                needsRead ||
                snapshot.scope !== scope ||
                Boolean(
                  proposal &&
                  (chosen.size || actionSelection.size || (includeOrder && proposal.slideOrder)),
                )
              }
              samples={themeSamples(snapshot.slides)}
              onApply={async (style, onlySlideId) => {
                if (!working) {
                  if (!access) return;
                  setNeedsRead(true);
                  const edits = slideThemeEdits(snapshot, style);
                  finishWrite(edits, await access.apply(snapshot, edits));
                  return;
                }
                const previous = working;
                const copy = working.file.themed(snapshot, style, onlySlideId);
                const applied = await showDesignedCopy({ ...working, file: copy });
                setThemeUndo({ previous, applied });
              }}
              onUndo={
                working && themeUndo?.applied === snapshot && !needsRead
                  ? async () => {
                      await showDesignedCopy(themeUndo.previous);
                      setThemeUndo(undefined);
                    }
                  : undefined
              }
            />
          )}
          <div className="ppt-layout-tool">
            <button
              className="secondary"
              disabled={busy || needsRead || scope !== snapshot.scope}
              aria-expanded={layoutOpen}
              onClick={() => setLayoutOpen(!layoutOpen)}
            >
              {t('布局', 'Layout')}
            </button>
            {layoutOpen && (
              <ToolSheet>
                <div className="ppt-field-grid">
                  <label>
                    {t('布局范围', 'Layout scope')}
                    <select
                      disabled={busy}
                      value={layoutTarget}
                      onChange={(e) => setLayoutTarget(e.target.value)}
                    >
                      <option value="all">{t('已读取的全部页', 'All slides in scope')}</option>
                      {snapshot.slides.map((s) => (
                        <option key={s.id} value={s.id}>
                          {s.index + 1}. {s.title}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    {t('布局调整', 'Layout adjustment')}
                    <select
                      disabled={busy}
                      value={layoutAction}
                      onChange={(e) => setLayoutAction(e.target.value)}
                    >
                      <option value="align">
                        {t('对齐、越界与轻微重叠', 'Alignment, overflow and shallow overlaps')}
                      </option>
                      <option value="swap">
                        {t('交换图文位置', 'Swap image and text columns')}
                      </option>
                    </select>
                  </label>
                </div>
                <button
                  className="secondary"
                  disabled={busy || needsRead || scope !== snapshot.scope}
                  onClick={() =>
                    void quick(() => {
                      const view = draftView!;
                      const scoped =
                        layoutTarget === 'all'
                          ? view
                          : { ...view, slides: view.slides.filter((s) => s.id === layoutTarget) };
                      return (layoutAction === 'swap' ? swapPictureColumns : optimizeLayout)(
                        scoped,
                      );
                    })
                  }
                >
                  {t('预览布局改动', 'Preview layout changes')}
                </button>
              </ToolSheet>
            )}
          </div>
          {!(working || access?.capabilities.backgrounds) && (
            <p className="field-help ppt-toolbar__note">
              {t(
                '此 PowerPoint 入口不支持直接应用主题。请在「工作副本」打开 PPTX 后换主题。',
                'This PowerPoint entry cannot apply a theme in place. Open a PPTX on Working copy to change themes.',
              )}
            </p>
          )}
        </div>
      )}
      {!card && (
        <section className="ppt-compose" aria-label={t('已有页面编辑', 'Edit existing slides')}>
          {initialCopy && (
            <h2 ref={editHeading} tabIndex={-1}>
              {t('编辑生成稿工作副本', 'Edit the generated working copy')}
            </h2>
          )}
          {target === 'copy' && !initialCopy && (
            <div className="ppt-file-actions">
              <label className="secondary ppt-file-button">
                {t('打开 PPTX 工作副本', 'Open a PPTX working copy')}
                <input
                  type="file"
                  accept=".pptx"
                  disabled={busy}
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    e.target.value = '';
                    if (f) void openCopy(f);
                  }}
                />
              </label>
              {host?.capabilities.backup && (
                <button className="text-button" disabled={busy} onClick={() => void openCopy()}>
                  {t('读取当前稿为工作副本', 'Use a copy of the open deck')}
                </button>
              )}
            </div>
          )}
          {sources}
          {working && (
            <div className="ppt-working-file">
              <strong>{working.name}.pptx</strong>
              <div className="button-row">
                <button
                  className="secondary"
                  disabled={busy}
                  onClick={() => void exportCopy(false)}
                >
                  {t('下载工作副本', 'Download working copy')}
                </button>
                {host?.capabilities.create && (
                  <button
                    className="secondary"
                    disabled={busy}
                    onClick={() => void exportCopy(true)}
                  >
                    {t('在 PowerPoint 打开副本', 'Open copy in PowerPoint')}
                  </button>
                )}
              </div>
            </div>
          )}
          {waiting ? (
            <p className="field-help">
              {t(
                '打开一个 PPTX，或把当前演示稿读取为副本。修改保存在副本中，可下载或在 PowerPoint 打开。',
                'Open a PPTX, or use a copy of the open deck. Your edits stay in the copy until you download it or open it in PowerPoint.',
              )}
            </p>
          ) : (
            <div className="ppt-field-grid">
              <label>
                {t('页面范围', 'Slide range')}
                <select
                  aria-label={t('页面范围', 'Slide range')}
                  value={scope}
                  disabled={busy}
                  onChange={(e) => {
                    setScope(e.target.value as 'selected' | 'all');
                    setConfirmed(false);
                  }}
                >
                  <option value="selected" disabled={!access?.capabilities.selected}>
                    {t('当前选中页', 'Selected slides')}
                  </option>
                  <option value="all">{t('整份演示稿', 'Entire deck')}</option>
                </select>
              </label>
              <button
                className="secondary"
                disabled={busy || !access?.capabilities.read}
                onClick={() => void read()}
              >
                <RefreshCw size={16} />
                {snapshot
                  ? t('重新读取页面', 'Read slides again')
                  : t('读取页面与对象', 'Read slides and objects')}
              </button>
            </div>
          )}
          {needsRead && !proposal && (
            <MessageBar intent="warning">
              {t(
                '请重新读取页面，确认当前演示稿和编辑范围。',
                'Read the slides again to confirm the presentation and editing range.',
              )}
            </MessageBar>
          )}
          {!waiting && !access?.capabilities.read && (
            <MessageBar intent="warning">
              {t(
                '当前 PowerPoint 无法读取页面。可在「工作副本」打开本地 PPTX 后编辑。',
                "This PowerPoint can't read its slides. Open a local PPTX on Working copy to edit it.",
              )}
            </MessageBar>
          )}
          {snapshot && (
            <>
              <p className="ppt-scope">
                {t(
                  `已读取 ${snapshot.slides.length} 页 · ${objectCount} 个对象 · `,
                  `Read ${englishCount(snapshot.slides.length, 'slide')} · ${englishCount(objectCount, 'object')} · `,
                )}
                {snapshot.size
                  ? t(
                      `${snapshot.size.width} × ${snapshot.size.height} 磅`,
                      `${snapshot.size.width} × ${snapshot.size.height} pt`,
                    )
                  : t('页面尺寸不可用', 'Slide size unavailable')}
              </p>
              <details className="ppt-page-list">
                <summary>{t('查看读取范围与检查结果', 'Review slides and findings')}</summary>
                <ol>
                  {snapshot.slides.map((s) => (
                    <li key={s.id}>
                      <span>
                        {t('第 ', 'Slide ')}
                        {s.index + 1}
                        {t(' 页 · ', ' · ')}
                        {s.title}
                      </span>
                      {access?.capabilities.thumbnail && (
                        <button
                          className="text-button"
                          disabled={busy}
                          onClick={() =>
                            void run(t('读取页面缩略图', 'Reading slide thumbnail'), async () => {
                              setThumbnail(await access.thumbnail(s.id));
                            })
                          }
                        >
                          {t('预览原页', 'Preview original slide')}
                        </button>
                      )}
                    </li>
                  ))}
                </ol>
                {findings.length ? (
                  <ul>
                    {findings.map((f, i) => (
                      <li key={i}>{f}</li>
                    ))}
                  </ul>
                ) : (
                  <p className="field-help">
                    {t(
                      '未发现明显的越界或文字密度问题；这不代替视觉检查。',
                      'No obvious overflow or dense text was found. Check the slides visually.',
                    )}
                  </p>
                )}
                {snapshot.skipped > 0 && (
                  <p className="field-help">
                    {snapshot.skipped}
                    {t(
                      ' 个图表、表格、组合或 SmartArt 对象只读取位置，内部文字和数据未展开。',
                      ' charts, tables, groups or SmartArt objects were read by position only. Their internal text and data were skipped.',
                    )}
                  </p>
                )}
                {thumbnail && (
                  <img
                    className="original-slide-image"
                    src={thumbnail}
                    alt={t('当前读取的 PowerPoint 原页', 'Original PowerPoint slide')}
                  />
                )}
              </details>
              {selectedObjects && (
                <label className="checkbox-label ppt-only-selected">
                  <input
                    type="checkbox"
                    disabled={busy}
                    checked={onlySelected}
                    onChange={(e) => setOnlySelected(e.target.checked)}
                  />
                  {t(
                    `只改选中的 ${selectedObjects.length} 个对象`,
                    `Change only the ${englishCount(selectedObjects.length, 'selected object')}`,
                  )}
                </label>
              )}
              <label
                className="field-label"
                htmlFor={initialCopy ? 'generated-copy-brief' : 'ppt-edit-brief'}
              >
                {t('编辑要求', 'Editing instructions')}
              </label>
              <textarea
                id={initialCopy ? 'generated-copy-brief' : 'ppt-edit-brief'}
                rows={4}
                maxLength={6000}
                disabled={busy}
                value={brief}
                onChange={(e) => {
                  setBrief(e.target.value);
                  setConfirmed(false);
                }}
                placeholder={t(
                  '例如：根据素材中的最新季度报告，更新选中页的结论；把正文压缩到 3 个要点，统一标题字号，并整理对象布局。',
                  'Example: Update the conclusions using the latest report. Limit the body to three bullets, standardize title sizes and align the objects.',
                )}
              />
              <p className="field-help">
                {t('将参考 ', 'Using ')}
                {context.materials.length}{' '}
                {t(
                  '份素材。明确指定整稿或页码时会读取相应页面，并列出待确认的改动。',
                  'source(s). Requests for the whole deck or numbered slides read the required pages for review.',
                )}
              </p>
              <button
                className="primary"
                disabled={busy || !brief.trim() || needsRead || scope !== snapshot.scope}
                onClick={() => void generate()}
              >
                <Sparkles size={17} />
                {t('生成局部修改方案', 'Generate edit proposal')}
              </button>
              {draftView && (
                <SlideTools
                  key={readKey + ':' + scope}
                  snapshot={draftView}
                  context={visualContext}
                  pickPicture={localPictures.pick}
                  disabled={busy || needsRead || scope !== snapshot.scope}
                  full={!!working}
                  canImage={!!host?.capabilities.pictureBackground}
                  canGradient={!!host?.capabilities.gradient}
                  demo={demo && !!snapshot.slides[0]?.id.startsWith('demo-')}
                  stage={quick}
                  notice={notify}
                  focus={(slide, id) => {
                    if (access?.focus)
                      void run(t('定位页面', 'Locating slide'), async () =>
                        access.focus!(slide.id, id),
                      );
                  }}
                  comment={(s, text, id) => void comment(s, text, id)}
                />
              )}
              <details className="ppt-quick">
                <summary>{t('批量编辑与排版工具', 'Batch editing and layout')}</summary>
                <h3>{t('统一文字样式', 'Standardize text styles')}</h3>
                <div className="ppt-field-grid">
                  <label>
                    {t('字体', 'Font')}
                    <select value={font} disabled={busy} onChange={(e) => setFont(e.target.value)}>
                      <option value="">{t('保留原字体', 'Keep original fonts')}</option>
                      <option>Aptos</option>
                      <option>Arial</option>
                      <option value="等线">{t('等线', 'DengXian')}</option>
                      <option>PingFang SC</option>
                    </select>
                  </label>
                  <label>
                    {t('标题颜色', 'Title color')}
                    <input
                      type="color"
                      value={accent}
                      disabled={busy}
                      onChange={(e) => setAccent(e.target.value)}
                    />
                  </label>
                </div>
                <p className="field-help">
                  {t(
                    '标题 30 磅，正文 20 磅；保留页脚与原字体。选择新字体时，混合字体会统一；中文或缺失字体可能由 Office 替换，应用后会列出。',
                    'Titles use 30 pt and body text 20 pt. Footers and original fonts are preserved unless you select a font. Mixed fonts will then be unified. Office may substitute missing fonts; they are listed after you apply.',
                  )}
                </p>
                <button
                  className="secondary"
                  disabled={busy || needsRead || scope !== snapshot.scope}
                  onClick={() => void quick(() => styleProposal(draftView!, font, accent))}
                >
                  {t('预览统一样式', 'Preview styles')}
                </button>
                <h3>{t('批量查找替换', 'Find and replace')}</h3>
                <label>
                  {t('查找文字', 'Find text')}
                  <input
                    value={find}
                    maxLength={100}
                    disabled={busy}
                    onChange={(e) => setFind(e.target.value)}
                  />
                </label>
                <label>
                  {t('替换为', 'Replace with')}
                  <input
                    value={replacement}
                    maxLength={200}
                    disabled={busy}
                    onChange={(e) => setReplacement(e.target.value)}
                  />
                </label>
                <button
                  className="secondary"
                  disabled={busy || !find || needsRead || scope !== snapshot.scope}
                  onClick={() => void quick(() => replaceProposal(draftView!, find, replacement))}
                >
                  {t('预览批量替换', 'Preview replacements')}
                </button>
                <h3>{t('选中对象排版', 'Align selected objects')}</h3>
                <p className="field-help">
                  {t(
                    '先在同一页多选对象，再读取“当前选中页”。等距排列需至少 3 个对象。',
                    'Select objects on one slide, then read Selected slides. Horizontal distribution requires at least three objects.',
                  )}
                </p>
                <div className="button-row">
                  {(['left', 'center', 'distribute'] as const).map((mode) => (
                    <button
                      key={mode}
                      className="secondary"
                      disabled={busy || needsRead || scope !== snapshot.scope || !snapshot.size}
                      onClick={() => void quick(() => alignProposal(snapshot, mode))}
                    >
                      {mode === 'left'
                        ? t('左对齐', 'Align left')
                        : mode === 'center'
                          ? t('居中对齐', 'Align centers')
                          : t('水平等距', 'Distribute horizontally')}
                    </button>
                  ))}
                </div>
                <h3>{t('调整页面顺序', 'Reorder slides')}</h3>
                <p className="field-help">
                  {t(
                    '只重排读取范围内的页面，范围外页面位置保持原样。选择整稿范围可调整全稿。',
                    'Only the slides you read will be reordered. Select Entire deck to change the order throughout the presentation.',
                  )}
                </p>
                <ol className="reorder-list">
                  {(proposal?.slideOrder || snapshot.slides.map((s) => s.id)).map((id, i, ids) => (
                    <li key={id}>
                      <span>
                        {i + 1}. {snapshot.slides.find((s) => s.id === id)?.title}
                      </span>
                      <div>
                        {[-1, 1].map((direction) => (
                          <button
                            key={direction}
                            className="icon-button"
                            aria-label={t(
                              `${i + 1} 页${direction < 0 ? '前移' : '后移'}`,
                              `Move slide ${i + 1} ${direction < 0 ? 'up' : 'down'}`,
                            )}
                            disabled={
                              busy ||
                              needsRead ||
                              scope !== snapshot.scope ||
                              !access?.capabilities.reorder ||
                              i + direction < 0 ||
                              i + direction >= ids.length
                            }
                            onClick={() =>
                              void quick(() => {
                                const order = [...ids];
                                [order[i], order[i + direction]] = [order[i + direction], order[i]];
                                return validateEdit(
                                  {
                                    summary: t(
                                      '调整已读取页面的顺序。',
                                      'Reorder the slides you read.',
                                    ),
                                    changes: [],
                                    slideOrder: order,
                                  },
                                  snapshot,
                                );
                              })
                            }
                          >
                            {direction < 0 ? <ArrowUp size={15} /> : <ArrowDown size={15} />}
                          </button>
                        ))}
                      </div>
                    </li>
                  ))}
                </ol>
              </details>
            </>
          )}
        </section>
      )}
      {applied && <p className="ppt-applied">{applied.summary}</p>}
      {outcome && <OutcomeNotes outcome={outcome} />}
      {applied && changeList && (
        <details className="ppt-again">
          <summary>
            {remaining
              ? t(
                  `还有 ${remaining} 项没有应用`,
                  `${englishCount(remaining, 'change')} not applied yet`,
                )
              : t('再次应用…', 'Apply again…')}
          </summary>
          {changeList}
        </details>
      )}
      {!card && !waiting && !(proposal && snapshot) && (
        <p className="ppt-empty">
          {t(
            '读取页面后，填写编辑要求并生成修改方案。',
            'Read the slides, then describe the edit and generate a proposal.',
          )}
        </p>
      )}
      {proposal && snapshot && !applied && (
        <section className="ppt-result" aria-label={t('改动预览', 'Change preview')}>
          {/* A card says how many in its header and on its button, and where in its footer. */}
          {!card && (
            <div className="section-heading">
              <h2 ref={reviewHeading} tabIndex={-1}>
                {t('改动预览', 'Change preview')}
              </h2>
              <span>
                {t(
                  `${proposal.changes.length} 个对象`,
                  `${englishCount(proposal.changes.length, 'object')}`,
                )}
                {proposal.actions?.length
                  ? t(
                      ` · ${proposal.actions.length} 项页面改动`,
                      ` · ${englishCount(proposal.actions.length, 'slide edit')}`,
                    )
                  : ''}
                {proposal.slideOrder ? t(' + 页序', ' + slide order') : ''}
              </span>
            </div>
          )}
          {!combined && <p>{proposal.summary}</p>}
          {only && outside !== undefined && (
            <p className="ppt-only">
              {t(
                `只改选中的 ${only.length} 个对象${outside ? `，没有采用对其他内容的 ${outside} 项改动` : ''}。`,
                `Only the ${englishCount(only.length, 'selected object')}.${outside ? ` ${englishCount(outside, 'change')} to anything else ${outside === 1 ? 'was' : 'were'} left out.` : ''}`,
              )}
            </p>
          )}
          <OmittedNotes omitted={omitted} snapshot={snapshot} />
          {!card &&
            (selectedCount > 0 ? (
              <p>
                {t(
                  `已选 ${selectedCount} 项改动，涉及第 ${ranges.join('、')} 页。`,
                  `${englishCount(selectedCount, 'selected edit')} on ${slideWord} ${ranges.join(', ')}.`,
                )}
              </p>
            ) : (
              <p>{t('请选择要应用的改动。', 'Select changes to apply.')}</p>
            ))}
          {!outdated &&
            access?.capabilities.gradient === 'picture' &&
            selected.actions?.some(
              (a) => a.kind === 'background' && a.fill.kind === 'gradient',
            ) && (
              <p className="field-help">
                {t(
                  '双色渐变将作为背景图片写入。要在 PowerPoint 中编辑渐变色标，请使用 PPTX 工作副本。',
                  'The two-color gradient will be saved as a background picture. Use a PPTX working copy for editable gradient stops.',
                )}
              </p>
            )}
          {changeList}
          {!card && (
            <EditingConversation
              id={initialCopy ? 'generated-copy-conversation' : 'slides-conversation'}
              turns={turns}
              value={followUp}
              onChange={setFollowUp}
              onSubmit={() => void refine()}
              onReset={() => {
                setTurns([]);
                setFollowUp('');
              }}
              disabled={busy}
              stale={outdated}
            />
          )}
          <p className="field-help">
            {working
              ? t(
                  '改动将保存到工作副本。可下载编辑结果，或重新打开原始 PPTX 重新开始。',
                  'Changes are saved in the working copy. Download your edits, or reopen the original PPTX to start over.',
                )
              : t(
                  '改写文字可能影响框内局部格式；统一字体会替换混合样式。应用前建议备份原稿，应用后可使用 Office 撤销。',
                  'Rewriting can change local formatting. Applying one font replaces mixed styles. Save a backup first. Use Office Undo to revert.',
                )}
          </p>
          {!card && bar && <InsertBar {...bar} />}
        </section>
      )}
    </div>
  );
  return card ? frame({ empty: !proposal && !applied, bar, children: flow }) : flow;
}
