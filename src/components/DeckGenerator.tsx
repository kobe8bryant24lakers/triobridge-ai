import './deck-generator.css';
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
import {
  ArrowDown,
  ArrowUp,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Download,
  FileInput,
  FilePenLine,
  ListOrdered,
  Presentation,
  Resize,
  ShieldCheck,
  Slides,
  Sparkles,
  TextFont,
  Trash2,
} from '../ui/icons';
import { ToolPanel } from './presentation/ToolPanel';
import { SheetSlot } from './presentation/ToolSheet';
import { Filmstrip } from './presentation/Filmstrip';
import { InsertBar, type InsertBarProps } from './presentation/InsertBar';
import { plainFrame, type CardFrame } from './presentation/card-frame';
import { SlideInspector } from './presentation/SlideInspector';
import { IconButton } from '../ui/Button';
import { cx } from '../ui/cx';
import { MessageBar } from '../ui/MessageBar';
import { useRevealOpened } from '../ui/reveal';
import { useWideLayout } from '../shell/useWideLayout';
import type {
  DeckContent,
  DeckSlide,
  MaterialContext,
  PageSize,
  PresentationAccess,
  PresentationInsertTarget,
} from '../presentation/types';
import { readTemplateTheme, type TemplateTheme } from '../presentation/template-theme';
import { readTemplateArt, type TemplateArt } from '../presentation/template-art';
import { loadTemplateFile, saveTemplateFile } from '../presentation/template-store';
import {
  allTables,
  deckMessages,
  fieldLimits,
  LAYOUT_LABELS,
  parseDeck,
  type ParsedDeck,
} from '../presentation/content';
import { sourceText, strayFigures, textTables, withTextTables } from '../presentation/text-data';
import { sectionNumber } from '../presentation/slide-scene';
import { chartData } from '../presentation/charts';
import {
  DEFAULT_THEME,
  downloadPresentation,
  presentationFile,
  renderDeck,
  STANDARD,
  WIDE,
} from '../presentation/render';
import { BackgroundPicker, useBackgroundPictures } from './SlideBackground';
import { SlideCanvas } from './SlideCanvas';
import type { PresentationRuntime } from './presentation-runtime';
import {
  appendEditingTurn,
  buildEditingFollowUp,
  type EditingTurn,
} from '../core/editing-conversation';
import { EditingConversation } from './EditingConversation';
import { ThemeDesigner } from './ThemeDesigner';
import { DeckReview, deckFindings } from './DeckReview';
import { DeckTitle } from './DeckTitle';
import { RedesignNotes } from './RedesignNotes';
import { DraftLayout } from './DraftLayout';
import { SlideRefinement } from './SlideRefinement';
import { planBar, revealPlanSlide, SlidePlan } from './SlidePlan';
import { DECK_STYLES, STYLE_HINTS, STYLE_LABELS, themeFonts } from '../presentation/design-themes';
import {
  applyPlan,
  demoDeckFromPlan,
  demoPlan,
  parsePlan,
  planContext,
  planDeckMessages,
  planMessages,
  type DeckPlan,
} from '../presentation/plan';
import {
  demoRedesign,
  parseRedesign,
  redesignCheck,
  redesignMessages,
  type Redesign,
} from '../presentation/redesign';

function demoDeck(count: number): DeckContent {
  const pages: DeckSlide[] = [
    {
      title: t('季度业务回顾 · 演示示例', 'Quarterly business review · Demo'),
      layout: 'cover',
      subtitle: t('固定示例，用于体验整稿生成流程', 'A sample deck to explore the workflow'),
      notes: t(
        '此为固定演示内容，未根据上传资料调用模型。',
        'This fixed example uses no model and does not use the uploaded materials.',
      ),
      sources: [],
    },
    {
      title: t('从服务效率到协作效率', 'Service and team performance'),
      layout: 'twoColumn',
      columns: [
        {
          heading: t('本季度进展', 'Progress this quarter'),
          bullets: [
            t('客户响应流程优化', 'Improved customer response times'),
            t('新版入门指南上线', 'Released the new onboarding guide'),
          ],
        },
        {
          heading: t('下季度重点', 'Next quarter'),
          bullets: [
            t('完善跨团队协作', 'Improve collaboration between teams'),
            t('持续跟踪客户反馈', 'Continue tracking customer feedback'),
          ],
        },
      ],
      notes: t('固定演示内容。', 'Fixed demo content.'),
      sources: [],
    },
    {
      title: t('三步落实行动计划', 'Three steps to put the plan into action'),
      layout: 'process',
      steps: [
        {
          title: t('梳理问题', 'Identify the issues'),
          detail: t('汇总客户与团队反馈', 'Gather feedback from customers and teams'),
        },
        {
          title: t('确定责任', 'Assign responsibility'),
          detail: t('分解任务与验收指标', 'Define tasks and acceptance criteria'),
        },
        {
          title: t('复盘改进', 'Review and improve'),
          detail: t('按周期检查实际效果', 'Check results regularly'),
        },
      ],
      notes: t('固定演示内容。', 'Fixed demo content.'),
      sources: [],
    },
  ];
  return {
    title: t('季度业务回顾 · 演示示例', 'Quarterly business review · Demo'),
    slides: Array.from({ length: count }, (_, i) =>
      structuredClone(
        i === count - 1
          ? ({
              title: t('下一步行动', 'Next steps'),
              layout: 'closing',
              subtitle: t('把讨论结果转化为具体任务', 'Turn the discussion into specific actions'),
              notes: t('固定演示内容。', 'Fixed demo content.'),
              sources: [],
            } as DeckSlide)
          : pages[i % pages.length],
      ),
    ),
  };
}
const TEMPLATE_KEY = 'triobridge.presentation.template-theme.v1';
const isHex = (value: unknown) => typeof value === 'string' && /^#[0-9A-F]{6}$/i.test(value);
/**
 * A remembered template. `art` is the id its logos and backgrounds were stored under, so only
 * this template's art comes back with it.
 */
type RememberedTemplate = TemplateTheme & { art?: string };
/** The last template theme used on this device, if storage has a usable one. */
function loadTemplate(): RememberedTemplate | undefined {
  try {
    const value = JSON.parse(localStorage.getItem(TEMPLATE_KEY) || 'null');
    const theme = value?.theme;
    return typeof value?.name === 'string' &&
      typeof theme?.font === 'string' &&
      [theme.accent, theme.ink, theme.background].every(isHex)
      ? value
      : undefined;
  } catch {
    return undefined;
  }
}
function rememberTemplate(value: RememberedTemplate) {
  try {
    localStorage.setItem(TEMPLATE_KEY, JSON.stringify(value));
  } catch {
    // Remembering is a convenience; the template still applies.
  }
}
const sameSize = (a: PageSize, b: PageSize) => a.width === b.width && a.height === b.height;
const inches = (points: number) => String(Math.round((points / 72) * 100) / 100);
function sizeName(size: PageSize) {
  if (sameSize(size, WIDE)) return '16:9';
  if (sameSize(size, STANDARD)) return '4:3';
  return t(
    `${inches(size.width)} × ${inches(size.height)} 英寸`,
    `${inches(size.width)} × ${inches(size.height)} in`,
  );
}

/** A deck's look: kept by the pane, so each new deck starts from the last one's. */
export interface DeckDesign {
  theme: typeof DEFAULT_THEME;
  ratio: string;
  /** The company template whose colours and fonts the deck uses, if any. */
  template?: { name: string; size?: PageSize };
  /** Its layouts and art, when it has some. */
  templateArt?: TemplateArt;
  /** Whether to build the deck inside the template's layouts. */
  includeArt: boolean;
}
export const DEFAULT_DESIGN: DeckDesign = { theme: DEFAULT_THEME, ratio: 'wide', includeArt: true };

export function DeckGenerator({
  onEditCopy,
  sources,
  variant = 'page',
  entry,
  design: sharedDesign,
  onDesignChange,
  handle,
  onStatus,
  frame = plainFrame,
  ...runtime
}: PresentationRuntime & {
  onEditCopy?: (file: File, pageIndex: number) => Promise<void> | void;
  /** The sources picker, shown first in the inputs. */
  sources?: ReactNode;
  /** A card in the thread: starts from `entry`, takes replies through `handle`, no form. */
  variant?: Variant;
  /** The sent request a card starts from: a new deck, or slides to make again. */
  entry?: { brief: string; count: number; redesign?: Redesign };
  /** The pane's deck design; without it the deck keeps its own. */
  design?: DeckDesign;
  onDesignChange?: (update: (previous: DeckDesign) => DeckDesign) => void;
  handle?: Ref<CardHandle>;
  onStatus?: (status: CardStatus) => void;
  /** Puts a card's parts in the card around it. */
  frame?: CardFrame;
}) {
  const { context, access, busy, run, request, notify, modelStamp } = runtime;
  const card = variant === 'card';
  // Slides made again keep the look of the ones they join, not the pane's deck design.
  const redesign = entry?.redesign;
  const localPictures = useBackgroundPictures(run);
  // The split button's toggle, and whichever control opened the insert confirmation,
  // so 返回预览 can return focus to it.
  const insertMenu = useRef<HTMLButtonElement>(null);
  const confirmFrom = useRef<HTMLElement | null>(null);
  // One of the toolbar's deck settings is open at a time; a card has one 设计 panel.
  const [designPanel, setDesignPanel] = useState<'template' | 'style' | 'size' | 'design'>();
  const [brief, setBrief] = useState(entry?.brief ?? ''),
    [countInput, setCountInput] = useState(String(entry?.count ?? 8));
  // The design: the pane's when it passes one, otherwise this deck's own. Every change is a
  // functional update, so changes made together (a theme and no template) all land.
  const [ownDesign, setOwnDesign] = useState<DeckDesign>(
    redesign ? { ...DEFAULT_DESIGN, theme: redesign.theme } : (sharedDesign ?? DEFAULT_DESIGN),
  );
  const { theme, ratio, template, templateArt, includeArt } = sharedDesign ?? ownDesign;
  const updateDesign = onDesignChange ?? setOwnDesign;
  const setTheme = (next: DeckDesign['theme']) => updateDesign((d) => ({ ...d, theme: next }));
  const setRatio = (next: string) => updateDesign((d) => ({ ...d, ratio: next }));
  const setTemplate = (next?: DeckDesign['template']) =>
    updateDesign((d) => ({ ...d, template: next }));
  const setTemplateArt = (next?: TemplateArt) => updateDesign((d) => ({ ...d, templateArt: next }));
  const setIncludeArt = (next: boolean) => updateDesign((d) => ({ ...d, includeArt: next }));
  const [lastTemplate, setLastTemplate] = useState(loadTemplate),
    templateInput = useRef<HTMLInputElement>(null);
  const art = includeArt ? templateArt : undefined;
  const footer = redesign?.theme.footer;
  const deckTheme = useMemo(
    () => ({ ...theme, ...(art && { frame: art.frame }), ...(footer !== undefined && { footer }) }),
    [art, theme, footer],
  );
  const artFor = (slide: DeckSlide) =>
    art &&
    (slide.layout === 'cover' || slide.layout === 'closing'
      ? art.art.cover
      : slide.layout === 'section'
        ? art.art.section
        : art.art.content);
  // Inside a template the deck takes the template's size; slides made again, their originals'.
  const deckSize = art
    ? art.size
    : redesign?.size
      ? redesign.size
      : ratio === 'template' && template?.size
        ? template.size
        : ratio === 'standard'
          ? STANDARD
          : WIDE;
  const customSize =
    template?.size && !sameSize(template.size, WIDE) && !sameSize(template.size, STANDARD)
      ? template.size
      : undefined;
  const [draft, setDraft] = useState<DeckContent>(),
    [usedContext, setUsedContext] = useState<MaterialContext>(),
    [stamp, setStamp] = useState(''),
    [page, setPage] = useState(0),
    [confirmAppend, setConfirmAppend] = useState<false | 'end' | PresentationInsertTarget>(false),
    [appended, setAppended] = useState<false | 'done' | 'check'>(false),
    // The slide a deck went in after, counted before it did; 0 at the end.
    [insertedAfter, setInsertedAfter] = useState(0);
  const [plan, setPlan] = useState<DeckPlan>(),
    [planStamp, setPlanStamp] = useState(''),
    [previousPlan, setPreviousPlan] = useState<DeckPlan>(),
    [planOpen, setPlanOpen] = useState(false),
    // The plan's one slide open to its fields.
    [planSlide, setPlanSlide] = useState<number>(),
    // In the pane, the shown slide's fields: a card starts with them folded.
    [fieldsOpen, setFieldsOpen] = useState(!card);
  const planHeading = useRef<HTMLHeadingElement>(null);
  const planDetails = useRef<HTMLDetailsElement>(null);
  useRevealOpened(planDetails, planOpen, false);
  const focusPlan = useRef(false);
  useEffect(() => {
    if (plan && focusPlan.current) {
      planHeading.current?.focus();
      focusPlan.current = false;
    }
  }, [plan]);
  const previewHeading = useRef<HTMLHeadingElement>(null);
  const slidePicker = useRef<HTMLSelectElement>(null);
  const thumbStrip = useRef<HTMLOListElement>(null);
  const focusGeneratedPreview = useRef(false);
  useEffect(() => {
    if (draft && focusGeneratedPreview.current) {
      previewHeading.current?.focus();
      focusGeneratedPreview.current = false;
    }
  }, [draft]);
  const [undoDesign, setUndoDesign] = useState<{
    before: DeckContent;
    after: DeckContent;
    beforeTheme: typeof theme;
    afterTheme: typeof theme;
    kind: 'theme' | 'layout' | 'text' | 'remove';
    page: number;
  }>();
  const canUndo = undoDesign?.after === draft && undoDesign?.afterTheme === theme;
  function undoLastDesign() {
    if (undoDesign && canUndo) {
      setDraft(undoDesign.before);
      if (undoDesign.kind === 'remove') setPage(undoDesign.page);
      updateTheme(undoDesign.beforeTheme);
      setUndoDesign(undefined);
    }
  }
  function changeDesign(
    next: DeckContent,
    nextTheme: typeof theme,
    kind: 'theme' | 'layout' | 'text' | 'remove',
  ) {
    if (!draft) return;
    setUndoDesign({
      before: draft,
      after: next,
      beforeTheme: theme,
      afterTheme: nextTheme,
      kind,
      page,
    });
    setDraft(next);
    updateTheme(nextTheme);
    if (kind === 'theme') {
      setTemplate(undefined);
      setTemplateArt(undefined);
    }
  }
  const [turns, setTurns] = useState<EditingTurn[]>([]),
    [followUp, setFollowUp] = useState(''),
    [planTurns, setPlanTurns] = useState<EditingTurn[]>([]);
  const count = Number(countInput),
    validCount = Number.isInteger(count) && count >= 2 && count <= 20;
  const fingerprint = JSON.stringify([
    brief,
    count,
    context.materials.map((m) => [m.id, m.name, m.text, m.tables, m.image?.modelData]),
    context.includeImages,
    modelStamp,
  ]);
  const outdated = Boolean(draft && stamp !== fingerprint);
  function updateTheme(next: typeof theme) {
    setTheme(next);
    setAppended(false);
    setConfirmAppend(false);
  }
  /** Applies a template; `storedId` names art restored from the store, which is not saved again. */
  function applyTemplate(value: RememberedTemplate, withArt?: TemplateArt, storedId?: string) {
    // A template brings colours and fonts; the style stays the one chosen.
    const { style: _remembered, ...picked } = value.theme;
    updateTheme({ ...picked, ...(theme.style && { style: theme.style }) });
    setTemplate({ name: value.name, size: value.size });
    setTemplateArt(withArt);
    setIncludeArt(true);
    if (value.size)
      setRatio(
        sameSize(value.size, WIDE)
          ? 'wide'
          : sameSize(value.size, STANDARD)
            ? 'standard'
            : 'template',
      );
    const id =
      withArt && (storedId ?? `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`);
    const remembered: RememberedTemplate = { ...value, ...(id && { art: id }) };
    setLastTemplate(remembered);
    rememberTemplate(remembered);
    if (withArt && id && !storedId) void saveTemplateFile({ id, bytes: withArt.bytes });
  }
  /** Reads a template's theme and, when it has any, its layouts and art. */
  async function readTemplate(file: Blob, name: string) {
    const [value, withArt] = await Promise.all([
      readTemplateTheme(file, name, theme),
      readTemplateArt(file).catch(() => undefined),
    ]);
    applyTemplate(value, withArt);
  }
  function readTemplateFile(file: File) {
    void run(t('读取模板主题', 'Reading the template theme'), async () => {
      await readTemplate(file, file.name.replace(/\.(pptx|potx)$/i, '') || file.name);
    });
  }
  function applyLastTemplate(value: RememberedTemplate) {
    void run(t('读取上次的模板', 'Loading the last template'), async () => {
      // Only art stored under this template's id is its own; another template's never returns.
      const stored = value.art ? await loadTemplateFile() : undefined;
      const withArt =
        stored && stored.id === value.art
          ? await readTemplateArt(new Blob([stored.bytes])).catch(() => undefined)
          : undefined;
      applyTemplate(value, withArt, withArt && stored?.id);
      if (value.art && !withArt)
        notify(
          t(
            '已恢复模板的颜色和字体。要带入徽标和背景，请重新选择模板文件。',
            'Restored the template’s colours and fonts. To include its logos and backgrounds, choose the template file again.',
          ),
        );
    });
  }
  function readOpenPresentation() {
    if (!access?.capabilities.backup) return;
    void run(t('读取当前演示稿主题', 'Reading the open presentation’s theme'), async () => {
      let file: Blob;
      try {
        file = await access.backup();
      } catch {
        // The export's own messages are written for backups; explain it for templates instead.
        throw Error(
          t(
            '无法读取当前演示稿。请先保存，或另存为 .pptx 后用「使用模板文件…」选择它。',
            'Couldn’t read the open presentation. Save it first, or save a copy as .pptx and choose it with “Use a template file…”.',
          ),
        );
      }
      await readTemplate(file, t('当前演示稿', 'Open presentation'));
    });
  }
  function restoreDefaultTheme() {
    updateTheme(redesign?.theme ?? DEFAULT_THEME);
    setTemplate(undefined);
    setTemplateArt(undefined);
    setRatio('wide');
  }
  /** Applies `patch` to the slide shown; a field set to undefined is removed. */
  function updatePage(patch: Partial<DeckSlide>) {
    const apply = (slide: DeckSlide) => {
      const next = { ...slide, ...patch };
      for (const key of Object.keys(patch) as (keyof DeckSlide)[])
        if (patch[key] === undefined) delete next[key];
      return next;
    };
    setDraft((d) =>
      d ? { ...d, slides: d.slides.map((s, i) => (i === page ? apply(s) : s)) } : d,
    );
    setAppended(false);
    setConfirmAppend(false);
  }
  // Shared by one-step generation and building from a plan.
  function acceptDeck({ tables, ...result }: ParsedDeck, sources = context) {
    // A card leaves focus in the box; the deck shows in the thread.
    focusGeneratedPreview.current = !card;
    // A card's tools move under the slide; one left open on the plan would push it away.
    if (card) setDesignPanel(undefined);
    setPlanOpen(false);
    setDraft(result);
    setUsedContext(withTextTables(sources, tables));
    setStamp(fingerprint);
    setPage(0);
    setAppended(false);
    setConfirmAppend(false);
    setTurns([{ instruction: brief, result: JSON.stringify(result) }]);
    setFollowUp('');
    // A card's header says what it now holds.
    if (!card)
      notify(
        t(
          `已生成 ${result.slides.length} 页。请预览内容与来源，再打开或下载 PPT。`,
          `Generated ${result.slides.length} slides. Review their content and sources before opening or downloading the deck.`,
        ),
      );
  }
  async function generate() {
    await run(
      t('根据素材生成整套 PPT', 'Generating a deck from files'),
      async (signal) => {
        const messages = deckMessages(context, brief, count),
          raw = await request(
            messages,
            signal,
            JSON.stringify(demoDeck(count)),
            'presentation-deck',
          );
        if (signal.aborted) return;
        acceptDeck(parseDeck(raw, context, count));
      },
      true,
    );
  }
  async function makePlan() {
    await run(
      t('规划页面', 'Planning slides'),
      async (signal) => {
        const raw = await request(
          planMessages(context, brief, count),
          signal,
          JSON.stringify(demoPlan(count)),
          'presentation-deck',
        );
        if (signal.aborted) return;
        const result = parsePlan(raw, context, count);
        focusPlan.current = !card;
        setPreviousPlan(plan);
        setPlan(result);
        setPlanStamp(fingerprint);
        setPlanOpen(true);
        setPlanSlide(undefined);
        setPlanTurns([{ instruction: brief, result: JSON.stringify(result) }]);
        if (!card)
          notify(
            t(
              `已规划 ${result.slides.length} 页。检查每页结论、版式和要点，再按规划生成。`,
              `Planned ${englishCount(result.slides.length, 'slide')}. Check each takeaway, layout and set of points, then build the deck.`,
            ),
          );
      },
      true,
    );
  }
  async function redesignSlides(redesign: Redesign) {
    await run(
      t('重做页面', 'Redesigning the slides'),
      async (signal) => {
        const raw = await request(
          redesignMessages(context, brief, redesign),
          signal,
          demoRedesign(),
          'presentation-deck',
        );
        if (signal.aborted) return;
        acceptDeck(parseRedesign(raw, context, redesign));
      },
      true,
    );
  }
  async function buildFromPlan() {
    if (!plan) return;
    const confirmed = plan;
    const sources = planContext(confirmed, context);
    await run(
      t('按规划生成整套 PPT', 'Building the deck from the plan'),
      async (signal) => {
        const raw = await request(
          planDeckMessages(context, brief, confirmed),
          signal,
          JSON.stringify(demoDeckFromPlan(confirmed, sources)),
          'presentation-deck',
        );
        if (signal.aborted) return;
        const deck = parseDeck(raw, sources, confirmed.slides.length, true);
        acceptDeck(applyPlan(deck, confirmed), sources);
      },
      true,
    );
  }
  /** A reply to a plan: the plan as it stands, revised; it keeps its slide count. */
  async function refinePlan(words: string) {
    const instruction = words.trim();
    if (!plan || busy || !instruction) return;
    const current = JSON.stringify(plan);
    const pages = plan.slides.length;
    await run(
      t('根据对话调整页面规划', 'Refining the slide plan'),
      async (signal) => {
        const raw = await request(
          buildEditingFollowUp(
            planMessages(context, brief, pages, instruction),
            planTurns,
            current,
            instruction,
          ),
          signal,
          current,
          'presentation-deck',
        );
        if (signal.aborted) return;
        // Data the reply leaves out stays as it is.
        const result = parsePlan(raw, planContext(plan, context), pages);
        setPreviousPlan(plan);
        setPlan(result);
        setPlanStamp(fingerprint);
        setPlanTurns((previous) =>
          appendEditingTurn(previous, current, instruction, JSON.stringify(result)),
        );
        notify(
          runtime.demo
            ? t(
                '固定演示保留当前规划；连接真实模型后可按对话调整。',
                'The demo keeps the current plan. Connect a model to refine it through conversation.',
              )
            : t(
                '已更新页面规划，请检查后按规划生成。',
                'Slide plan updated. Review it, then build the deck.',
              ),
        );
      },
      true,
    );
  }
  async function refine(words = followUp) {
    const instruction = words.trim();
    if (!draft || !usedContext || outdated || busy || !instruction) return;
    await run(
      redesign
        ? t('按要求修改重做的页', 'Refining the slides')
        : t('根据对话调整整套 PPT', 'Refining the deck'),
      async (signal) => {
        const current = JSON.stringify(draft);
        const pages = draft.slides.length;
        // Slides made again may become more or fewer, as the reply says.
        const reply = { said: instruction, pages };
        const messages = buildEditingFollowUp(
          redesign
            ? redesignMessages(usedContext, brief, redesign, reply)
            : deckMessages(usedContext, brief, pages, instruction),
          turns,
          current,
          instruction,
        );
        const raw = await request(messages, signal, current, 'presentation-deck');
        if (signal.aborted) return;
        const sources = localPictures.withPictures(usedContext);
        const { tables, ...result } = redesign
          ? parseRedesign(raw, sources, redesign, reply)
          : parseDeck(raw, sources, pages);
        setUsedContext(withTextTables(usedContext, tables));
        setDraft(result);
        setPage((shown) => Math.min(shown, result.slides.length - 1));
        setTurns((previous) =>
          appendEditingTurn(previous, current, instruction, JSON.stringify(result)),
        );
        setFollowUp('');
        setAppended(false);
        setConfirmAppend(false);
        notify(
          runtime.demo
            ? t(
                '固定演示保留当前预览；连接真实模型后可按对话调整。',
                'The demo keeps the current preview. Connect a model to refine it through conversation.',
              )
            : redesign
              ? t('已更新，请检查后再插入。', 'Updated. Check the slides before inserting them.')
              : t(
                  '已更新整稿预览，请检查后再导出或插入。',
                  'Deck preview updated. Review it before exporting or inserting.',
                ),
        );
      },
      true,
    );
  }
  async function selectInsertionPoint() {
    setConfirmAppend(false);
    if (!access) return;
    await run(t('读取选中页', 'Reading the selected slide'), async () => {
      const target = await access.prepareInsert('selected');
      if (!target.afterSlideId || !target.slideIds.includes(target.afterSlideId))
        throw Error(
          t(
            '请在 PowerPoint 的缩略图中只选中一页，再插入。',
            'Select exactly one slide in the PowerPoint thumbnail pane and try again.',
          ),
        );
      setConfirmAppend(target);
    });
  }
  const selectedTarget = confirmAppend && confirmAppend !== 'end' ? confirmAppend : undefined;
  const anchorPage =
    selectedTarget?.afterSlideId &&
    selectedTarget.slideIds.indexOf(selectedTarget.afterSlideId) + 1;
  /** Where slides made again go: after the one they were made from, if it is still there. */
  async function besideOriginal({ after, read }: Redesign, host: PresentationAccess) {
    const target = await host.prepareInsert();
    // Another presentation may be in front by now, and number its slides the same way.
    const now = host.sameDocument && (await host.read('selected').catch(() => undefined));
    if (now && !host.sameDocument!(read, now))
      throw new Error(
        t(
          '当前演示稿已切换或另存，没有插入。请回到原来的演示稿再试，或在按钮旁的菜单中选择其他位置。',
          'Another presentation is in front, or this one was saved under a new name, so nothing was inserted. Go back to the original and try again, or choose another place from the menu beside the button.',
        ),
      );
    if (!target.slideIds.includes(after.id))
      throw new Error(
        t(
          `原第 ${after.index + 1} 页已不在演示稿中，没有插入。可以在按钮旁的菜单中选择其他位置。`,
          `Slide ${after.index + 1} is no longer in the presentation, so nothing was inserted. Choose another place from the menu beside the button.`,
        ),
      );
    return { target, afterSlideId: after.id };
  }
  /**
   * `where` inserts at once, as a card does (decision P2-2): at the end, after the slide
   * selected in PowerPoint, read now, or beside the original of slides made again. Without it,
   * an append follows the confirmation.
   */
  async function exportTo(
    target: 'download' | 'open' | 'append' | 'edit',
    where?: 'end' | 'selected' | 'original',
  ) {
    if (!draft || !usedContext || outdated || (target === 'append' && !confirmAppend && !where))
      return;
    await run(
      target === 'append'
        ? t('插入完整页面', 'Inserting slides')
        : t('构建可编辑 PPT', 'Building an editable deck'),
      async (signal) => {
        // Match the current deck when appending; never silently assume a custom slide size.
        const beside =
          where === 'original' && access && redesign
            ? await besideOriginal(redesign, access)
            : undefined;
        const insertTarget =
          target === 'append' && access
            ? (beside?.target ??
              (where === 'selected'
                ? await access.prepareInsert('selected')
                : (!where && selectedTarget) || (await access.prepareInsert())))
            : undefined;
        if (
          where === 'selected' &&
          (!insertTarget?.afterSlideId ||
            !insertTarget.slideIds.includes(insertTarget.afterSlideId))
        )
          throw Error(
            t(
              '请在 PowerPoint 的缩略图中只选中一页，再插入。',
              'Select exactly one slide in the PowerPoint thumbnail pane and try again.',
            ),
          );
        const pinned = where === 'selected' ? insertTarget : where ? undefined : selectedTarget;
        const afterSlideId = beside?.afterSlideId ?? pinned?.afterSlideId;
        const anchor = afterSlideId ? insertTarget!.slideIds.indexOf(afterSlideId) + 1 : 0;
        if (target === 'append' && !insertTarget?.size)
          throw new Error(
            t(
              '无法确认当前页面尺寸，请下载 PPT 后手动导入。',
              'The slide size could not be confirmed. Download the deck and import it in PowerPoint.',
            ),
          );
        // A deck built inside the template has the template's size, which this deck must share.
        if (art && insertTarget?.size && !sameSize(insertTarget.size, art.size))
          throw new Error(
            t(
              '当前演示稿的页面尺寸与模板不同。要插入，请取消勾选「带入徽标和背景」；也可以下载整稿。',
              'The open presentation’s slide size differs from the template’s. To insert, untick “Include logos and backgrounds”, or download the deck.',
            ),
          );
        const base64 = await renderDeck(
          draft,
          localPictures.withPictures(usedContext),
          deckTheme,
          insertTarget?.size || deckSize,
          art,
        );
        if (signal.aborted) return;
        if (target === 'edit' && onEditCopy) {
          await onEditCopy(presentationFile(base64, draft.title), page);
        }
        if (target === 'download') {
          downloadPresentation(base64, draft.title);
          notify(
            t(
              '已生成下载文件，请在 PowerPoint 中核对排版和数据。',
              'The deck is ready to download. Check its layout and data in PowerPoint.',
            ),
          );
        }
        if (target === 'open' && access) {
          await access.create(base64);
          notify(
            t(
              '已请求 PowerPoint 打开新演示稿，请查看新窗口并保存。',
              'A new presentation was requested. Check the new PowerPoint window and save the file.',
            ),
          );
        }
        if (target === 'append' && access && insertTarget) {
          setConfirmAppend(false);
          try {
            if (afterSlideId)
              await access.insert(base64, draft.slides.length, insertTarget, afterSlideId);
            else await access.insert(base64, draft.slides.length, insertTarget);
          } catch (error) {
            // The host may have written some pages before returning an error.
            setAppended('check');
            throw error;
          }
          setAppended('done');
          setInsertedAfter(anchor);
          // A card's footer says so itself.
          if (card) return;
          notify(
            anchor
              ? t(
                  `已在原第 ${anchor} 页后插入 ${draft.slides.length} 页，后续原页已顺延。`,
                  `Inserted ${englishCount(draft.slides.length, 'slide')} after original slide ${anchor}. The following slides moved down.`,
                )
              : t(
                  `已在当前演示稿末尾插入 ${draft.slides.length} 页，请检查页面。可使用 Office 撤销。`,
                  `Appended ${englishCount(draft.slides.length, 'slide')}. Check the end of the deck. You can undo the insertion in Office.`,
                ),
          );
        }
      },
    );
  }
  // A card plans from the request it was sent with, once (P2-1: the plan comes first). It starts
  // before the card is first painted, so the card opens as its wait.
  const started = useRef(false);
  useLayoutEffect(() => {
    if (!card || !entry || started.current) return;
    started.current = true;
    void (redesign ? redesignSlides(redesign) : makePlan());
  }, []);
  // A reply refines the deck, or the plan while there is no deck yet.
  useImperativeHandle(handle, () => ({
    reply: (words: string) => (draft ? refine(words) : refinePlan(words)),
  }));
  const status: CardStatus | undefined = card
    ? draft
      ? {
          // An outdated deck takes no reply until it is rebuilt, as on the page.
          ready: !outdated,
          written: appended === 'done',
          wide: true,
          title: redesign ? t('重做的页', 'Redesigned slides') : t('演示稿', 'Deck'),
          count: t(`${draft.slides.length} 页`, englishCount(draft.slides.length, 'slide')),
          text: [draft.title, ...draft.slides.map((slide, i) => `${i + 1}. ${slide.title}`)].join(
            '\n',
          ),
        }
      : {
          ready: Boolean(plan),
          written: false,
          title: redesign ? t('重做的页', 'Redesigned slides') : t('页面规划', 'Slide plan'),
          count: plan && t(`${plan.slides.length} 页`, englishCount(plan.slides.length, 'slide')),
          text: plan
            ? [plan.title, ...plan.slides.map((slide, i) => `${i + 1}. ${slide.title}`)].join('\n')
            : '',
        }
    : undefined;
  const statusKey = JSON.stringify(status);
  useEffect(() => {
    if (status) onStatus?.(status);
  }, [statusKey]);
  const current = draft?.slides[page];
  // One stable context per draft, so unchanged slide canvases skip re-drawing while editing.
  const previewContext = useMemo(
    () => usedContext && localPictures.withPictures(usedContext),
    [usedContext, localPictures.pictures],
  );
  const previewSize = deckSize;
  // Keep the selected thumbnail in view by scrolling the strip only, never the page.
  useEffect(() => {
    const strip = thumbStrip.current;
    const selected = strip?.querySelector<HTMLElement>('[aria-current="true"]');
    if (strip && selected && strip.scrollWidth > strip.clientWidth)
      strip.scrollLeft = selected.offsetLeft - (strip.clientWidth - selected.offsetWidth) / 2;
  }, [page, draft]);
  // Figures from text are looked for in the request, its replies and the text of the files.
  const said = [...planTurns, ...turns].map(({ instruction }) => instruction);
  const figureText = sourceText(context, brief, ...said);
  const planSources = plan ? planContext(plan, context) : context;
  const strayIn = (slide: DeckSlide) => {
    const id = slide.chart?.tableId ?? slide.tableId;
    const table = usedContext && textTables(usedContext).find((item) => item.id === id);
    return table ? strayFigures(table, figureText) : [];
  };
  const planActions =
    plan &&
    planBar({
      plan,
      context,
      busy,
      onBuild: () => void buildFromPlan(),
      onReplan: () => void makePlan(),
      onFix: (problem) => revealPlanSlide(problem, setPlanSlide),
    });
  const slidePlan = plan && (
    <SlidePlan
      plan={plan}
      context={planSources}
      text={figureText}
      busy={busy}
      outdated={planStamp !== fingerprint}
      canRestore={Boolean(previousPlan)}
      open={planSlide}
      onOpen={setPlanSlide}
      onChange={setPlan}
      onRestore={() => {
        setPlan(previousPlan);
        setPreviousPlan(undefined);
      }}
      headingRef={planHeading}
      // In a card, its header or the row it folds under names the plan.
      heading={!card}
    >
      {/* A plan card's footer holds its actions; anywhere else they end the plan. */}
      {planActions && !(card && !draft) && <InsertBar {...planActions} />}
    </SlidePlan>
  );
  const wide = useWideLayout();
  // On desktop a card's tools open beside the slide, over its fields.
  const [sheetSlot, setSheetSlot] = useState<HTMLElement | null>(null);
  // After a build the plan folds: under the brief on the page, under the deck in a card.
  const foldedPlan = plan && draft && (
    <details
      ref={planDetails}
      className="slide-plan-details ppt-section"
      open={planOpen}
      onToggle={(event) => setPlanOpen(event.currentTarget.open)}
    >
      <summary>
        <ListOrdered size={16} />
        <span>
          {t(
            `页面规划（${plan.slides.length} 页）`,
            `Slide plan (${englishCount(plan.slides.length, 'slide')})`,
          )}
        </span>
        <ChevronDown size={16} />
      </summary>
      {slidePlan}
    </details>
  );
  // The deck's slides as thumbnails.
  const filmstrip = draft && usedContext && (
    <Filmstrip
      count={draft.slides.length}
      current={page}
      onSelect={setPage}
      disabled={busy}
      label={t('幻灯片缩略图', 'Slide thumbnails')}
      itemLabel={(i) =>
        t(`第 ${i + 1} 页：${draft.slides[i].title}`, `Slide ${i + 1}: ${draft.slides[i].title}`)
      }
      renderThumbnail={(i) => (
        <SlideCanvas
          page={draft.slides[i]}
          index={i}
          total={draft.slides.length}
          context={previewContext!}
          theme={deckTheme}
          size={previewSize}
          art={artFor(draft.slides[i])}
          section={sectionNumber(draft.slides, i)}
          decorative
        />
      )}
      listRef={thumbStrip}
    />
  );
  // Using the draft: the first action the host offers is the main button, the rest sit
  // behind the split button. Inserting is blocked while busy, outdated or already tried.
  const insertBlocked = busy || outdated || Boolean(appended);
  const exportBlocked = busy || outdated;
  const download = {
    id: 'download',
    label: redesign
      ? t('下载重做的页', 'Download these slides')
      : t('下载完整 PPT', 'Download full deck'),
    icon: <Download size={16} />,
    disabled: exportBlocked,
    run: () => void exportTo('download'),
  };
  const appendAtEnd = {
    id: 'append',
    label: t('插入当前演示稿末尾', 'Append to current deck'),
    icon: <FileInput size={16} />,
    disabled: insertBlocked,
    run: () => void exportTo('append', 'end'),
  };
  // A card writes at once (P2-2): appending at the end leads, as the spec's write bar shows,
  // and for slides made again the place beside their original.
  const cardActions = [
    access?.capabilities.insert &&
      redesign && {
        id: 'original',
        label: t(
          `插入到第 ${redesign.after.index + 1} 页后`,
          `Insert after slide ${redesign.after.index + 1}`,
        ),
        icon: <FileInput size={16} />,
        disabled: insertBlocked,
        run: () => void exportTo('append', 'original'),
      },
    access?.capabilities.insert && !redesign && appendAtEnd,
    access?.capabilities.insert &&
      access.capabilities.selected && {
        id: 'selected',
        label: t('插入到选中页后', 'Insert after selected slide'),
        icon: <FileInput size={16} />,
        disabled: insertBlocked,
        run: () => void exportTo('append', 'selected'),
      },
    access?.capabilities.insert && redesign && appendAtEnd,
    access?.capabilities.create && {
      id: 'open',
      label: t('在 PowerPoint 中打开', 'Open in PowerPoint'),
      icon: <Presentation size={16} />,
      disabled: exportBlocked,
      run: () => void exportTo('open'),
    },
    download,
    onEditCopy && {
      id: 'edit',
      label: t('在工作副本中继续编辑', 'Continue editing in a working copy'),
      icon: <FilePenLine size={16} />,
      disabled: exportBlocked,
      run: () => void exportTo('edit'),
    },
  ];
  const pageActions = [
    access?.capabilities.insert &&
      access.capabilities.selected && {
        id: 'selected',
        label: t('插入到选中页后', 'Insert after selected slide'),
        icon: <FileInput size={16} />,
        disabled: insertBlocked,
        run: (trigger: HTMLElement | null) => {
          confirmFrom.current = trigger;
          void selectInsertionPoint();
        },
      },
    access?.capabilities.insert && {
      id: 'append',
      label: t('插入当前演示稿末尾', 'Append to current deck'),
      icon: <FileInput size={16} />,
      disabled: insertBlocked,
      run: (trigger: HTMLElement | null) => {
        confirmFrom.current = trigger;
        setConfirmAppend('end');
      },
    },
    access?.capabilities.create && {
      id: 'open',
      label: t('在 PowerPoint 中打开', 'Open in PowerPoint'),
      icon: <Presentation size={16} />,
      disabled: exportBlocked,
      run: () => void exportTo('open'),
    },
    onEditCopy && {
      id: 'edit',
      label: t('在工作副本中继续编辑', 'Continue editing in a working copy'),
      icon: <FilePenLine size={16} />,
      disabled: exportBlocked,
      run: () => void exportTo('edit'),
    },
  ];
  const deckActions = (card ? cardActions : pageActions).filter((action) => Boolean(action)) as {
    id: string;
    label: string;
    icon: ReactNode;
    disabled: boolean;
    run: (trigger: HTMLElement | null) => void;
  }[];
  const [mainAction, ...otherActions] = deckActions;
  // The page's main button follows the selection, which a note says; a card's says it itself.
  const insertNote = access?.capabilities.insert
    ? card
      ? redesign &&
        !appended &&
        t('原页保留，后面的页顺延。', 'The original stays; later slides move down.')
      : access.capabilities.selected
        ? t(
            '插入时以 PowerPoint 中选中的页为准，之后的页面顺延。',
            'Inserts after the slide selected in PowerPoint; later slides move down.',
          )
        : t('新页面添加在当前演示稿末尾。', 'New slides go at the end of the open presentation.')
    : t(
        '此入口无法将完整页面插入当前稿。可下载 PPTX，或使用支持插页的 PowerPoint 内嵌窗格。',
        'This entry cannot insert complete slides into the open presentation. Download the PPTX or use a supported PowerPoint task pane.',
      );
  // Using the draft: the page's pinned bar, or the card's footer.
  const bar: InsertBarProps | undefined = draft && {
    label: t('使用这份草稿', 'Use this draft'),
    written:
      card && appended === 'done'
        ? insertedAfter
          ? t(
              `已在原第 ${insertedAfter} 页后插入 ${draft.slides.length} 页`,
              `Inserted ${englishCount(draft.slides.length, 'slide')} after slide ${insertedAfter}`,
            )
          : t(
              `已在末尾插入 ${draft.slides.length} 页`,
              `Inserted ${englishCount(draft.slides.length, 'slide')} at the end`,
            )
        : undefined,
    // The note describes the main action; an open confirmation says what it will do.
    note: confirmAppend && !outdated ? undefined : insertNote,
    // In the pane a card has 下载完整 PPT in its header, where there is room.
    secondary:
      card && (!wide || mainAction?.id === 'download')
        ? undefined
        : {
            label: download.label,
            icon: download.icon,
            onClick: download.run,
            disabled: exportBlocked,
          },
    primary: mainAction && {
      label: mainAction.label,
      icon: mainAction.icon,
      disabled: mainAction.disabled,
      onClick: (event) => mainAction.run(event.currentTarget),
    },
    alternatives: otherActions
      .filter(
        ({ id }) =>
          !card ||
          (id !== 'download' &&
            !(appended === 'done' && ['append', 'selected', 'original'].includes(id))),
      )
      .map((action) => ({
        kind: 'item' as const,
        id: action.id,
        label: action.label,
        icon: action.icon,
        disabled: action.disabled,
        onSelect: () => action.run(insertMenu.current),
      })),
    menuLabel: t('更多使用方式', 'More ways to use this deck'),
    toggleRef: insertMenu,
    children: (
      <>
        {appended === 'check' && (
          <button
            type="button"
            className="secondary"
            disabled={busy || outdated}
            onClick={() => setAppended(false)}
          >
            {t(
              '已检查现有页面，重新选择插入位置',
              'I checked the slides. Choose an insertion point again',
            )}
          </button>
        )}
        {confirmAppend && !outdated && (
          <div className="ppt-confirm">
            <p>
              {anchorPage
                ? t(
                    `将在原第 ${anchorPage} 页后按预览顺序插入 ${draft.slides.length} 页。后续原页顺延。`,
                    `Insert ${englishCount(draft.slides.length, 'slide')} after original slide ${anchorPage}, in preview order. Following slides move down.`,
                  )
                : t(
                    `将在当前演示稿末尾新增 ${draft.slides.length} 页，按当前页面尺寸生成。请先保存原稿。`,
                    `Append ${englishCount(draft.slides.length, 'slide')} using this deck’s slide size. Save the original first.`,
                  )}
            </p>
            <div className="button-row">
              <button className="primary" disabled={busy} onClick={() => void exportTo('append')}>
                {t('确认插入 ', 'Confirm insertion of ')}
                {t(`${draft.slides.length} 页`, englishCount(draft.slides.length, 'slide'))}
              </button>
              <button
                className="secondary"
                disabled={busy}
                onClick={() => {
                  setConfirmAppend(false);
                  // Back where the insert started: the split toggle or the main button.
                  requestAnimationFrame(() => confirmFrom.current?.focus());
                }}
              >
                {t('返回预览', 'Back to preview')}
              </button>
            </div>
          </div>
        )}
      </>
    ),
  };
  // The slide's review findings; its refine tool and fields below are their fixes.
  const findings = draft
    ? (deckFindings(draft, strayIn, Boolean(redesign)).find((item) => item.index === page)
        ?.reasons ?? [])
    : [];
  // What planning and generating send, said once beside the buttons that send it.
  const checked = context.materials.length;
  const sentNote = checked
    ? t(
        `规划和生成会发送演示要求和已选的 ${checked} 份素材${context.includeImages ? '（含图片预览）' : ''}。`,
        `Planning and generating send the brief and ${englishCount(checked, 'selected file')}${context.includeImages ? ', with image previews' : ''}.`,
      )
    : t('规划和生成会发送演示要求。', 'Planning and generating send the brief.');
  const designToggle = (panel: 'template' | 'style' | 'size' | 'design') => (open: boolean) =>
    setDesignPanel(open ? panel : undefined);
  // The deck settings' fields: the page shows each in its own panel.
  const templateFields = (
    <>
      {redesign && !template && (
        <p className="field-help">
          {t(
            '沿用原页的字体、颜色和页面尺寸。',
            'Uses the original’s fonts, colors and page size.',
          )}
        </p>
      )}
      {template && (
        <p className="template-theme-status" role="status">
          {t(
            `正在使用模板：${template.name}${template.size ? `（${sizeName(template.size)}）` : ''}`,
            `Using template: ${template.name}${template.size ? ` (${sizeName(template.size)})` : ''}`,
          )}
        </p>
      )}
      <div className="button-row">
        <button
          type="button"
          className="secondary"
          disabled={busy}
          onClick={() => templateInput.current?.click()}
        >
          {t('使用模板文件…', 'Use a template file…')}
        </button>
        {access?.capabilities.backup && (
          <button
            type="button"
            className="secondary"
            disabled={busy}
            onClick={readOpenPresentation}
          >
            {t('使用当前演示稿', 'Use the open presentation')}
          </button>
        )}
        {lastTemplate && !template && (
          <button
            type="button"
            className="secondary"
            disabled={busy}
            onClick={() => applyLastTemplate(lastTemplate)}
          >
            {t(`使用上次的模板：${lastTemplate.name}`, `Use last template: ${lastTemplate.name}`)}
          </button>
        )}
        {(redesign ? theme !== redesign.theme : template) && (
          <button type="button" className="secondary" disabled={busy} onClick={restoreDefaultTheme}>
            {redesign
              ? t('改回原页的样式', 'Use the original’s look')
              : t('改回默认主题', 'Restore default theme')}
          </button>
        )}
      </div>
      <input
        ref={templateInput}
        type="file"
        hidden
        accept=".pptx,.potx"
        aria-label={t('选择模板文件', 'Choose a template file')}
        onChange={(event) => {
          const file = event.target.files?.[0];
          // Reset, so choosing the same file again reads it again.
          event.target.value = '';
          if (file) readTemplateFile(file);
        }}
      />
      {templateArt && (
        <label className="checkbox-label">
          <input
            type="checkbox"
            checked={includeArt}
            disabled={busy}
            onChange={(event) => setIncludeArt(event.target.checked)}
          />
          {t(
            '带入徽标和背景（使用模板版式）',
            'Include logos and backgrounds (use the template layouts)',
          )}
        </label>
      )}
      <p className="field-help">
        {t(
          '读取模板的颜色、字体、页面尺寸以及徽标和背景等版式图形，在本机处理，不发送给模型。',
          'Reads the template’s colours, fonts, page size and layout art such as logos and backgrounds on this device; nothing is sent to a model.',
        )}
      </p>
    </>
  );
  const styleFields = (
    <>
      <div className="ppt-field-grid">
        <label>
          {t('字体', 'Font')}
          <select
            value={theme.font}
            disabled={busy}
            onChange={(e) => updateTheme({ ...theme, font: e.target.value })}
          >
            {[...new Set([...themeFonts, theme.font])].map((f) => (
              <option key={f} value={f}>
                {f}
              </option>
            ))}
          </select>
        </label>
        <label>
          {t('主题色', 'Accent color')}
          <input
            type="color"
            value={theme.accent}
            disabled={busy}
            onChange={(e) => updateTheme({ ...theme, accent: e.target.value })}
          />
        </label>
      </div>
      <fieldset disabled={busy} className="deck-style-choice">
        <legend>{t('风格', 'Look')}</legend>
        {DECK_STYLES.map((style) => (
          <label key={style}>
            <input
              type="radio"
              name="deck-style"
              value={style}
              checked={(theme.style ?? 'classic') === style}
              onChange={() => updateTheme({ ...theme, style })}
            />
            {STYLE_LABELS[style]}
          </label>
        ))}
        <p className="field-help">{STYLE_HINTS[theme.style ?? 'classic']}</p>
      </fieldset>
      {/* Inside a template, slides show its layouts' backgrounds instead of a deck fill. */}
      <fieldset disabled={busy || Boolean(art)} className="ppt-tool-fields">
        <legend>{t('整稿默认背景', 'Deck background')}</legend>
        {art && (
          <p className="field-help">
            {t(
              '使用模板版式时，背景来自模板；可在「本页背景」中为单页另选背景。',
              'With the template layouts, the background comes from the template. Choose one for a single slide under Slide background.',
            )}
          </p>
        )}
        <BackgroundPicker
          fill={theme.fill || { kind: 'solid', color: theme.background }}
          context={localPictures.withPictures(context)}
          pickPicture={localPictures.pick}
          defaultColor={theme.background}
          onChange={(fill) => updateTheme({ ...theme, fill })}
        />
      </fieldset>
      <p className="field-help">
        {t(
          '使用本机 Office 可用字体；缺失字体会由 Office 替换。',
          'Office substitutes fonts that are unavailable on this computer.',
        )}
      </p>
    </>
  );
  const sizeFields = (
    <>
      <label>
        {t('页面比例', 'Aspect ratio')}
        <select
          value={ratio}
          disabled={busy || Boolean(art)}
          onChange={(e) => setRatio(e.target.value)}
        >
          <option value="wide">{t('宽屏 16:9', 'Widescreen 16:9')}</option>
          <option value="standard">{t('标准 4:3', 'Standard 4:3')}</option>
          {customSize && (
            <option value="template">
              {t(`模板尺寸（${sizeName(customSize)}）`, `Template size (${sizeName(customSize)})`)}
            </option>
          )}
        </select>
      </label>
      {art && (
        <p className="field-help">
          {t(
            '使用模板版式时页面尺寸与模板一致。',
            'With the template layouts, the slide size matches the template.',
          )}
        </p>
      )}
    </>
  );
  // A card gathers the three under one 设计 panel, beside the plan and the deck.
  const designTools = card ? (
    <ToolPanel
      id="deck-design"
      label={t('设计', 'Design')}
      icon={<Slides size={16} />}
      open={designPanel === 'design'}
      onToggle={designToggle('design')}
    >
      <section className="deck-design-group" aria-labelledby="deck-design-template">
        <h3 id="deck-design-template">{t('模板', 'Template')}</h3>
        {templateFields}
      </section>
      <section className="deck-design-group" aria-labelledby="deck-design-style">
        <h3 id="deck-design-style">{t('样式', 'Style')}</h3>
        {styleFields}
      </section>
      {!redesign && (
        <section className="deck-design-group" aria-labelledby="deck-design-size">
          <h3 id="deck-design-size">{t('尺寸', 'Size')}</h3>
          {sizeFields}
        </section>
      )}
    </ToolPanel>
  ) : (
    <>
      <ToolPanel
        id="deck-template"
        label={t('模板', 'Template')}
        icon={<Slides size={16} />}
        open={designPanel === 'template'}
        onToggle={designToggle('template')}
      >
        {templateFields}
      </ToolPanel>
      <ToolPanel
        id="deck-style"
        label={t('样式', 'Style')}
        icon={<TextFont size={16} />}
        open={designPanel === 'style'}
        onToggle={designToggle('style')}
      >
        {styleFields}
      </ToolPanel>
      <ToolPanel
        id="deck-size"
        label={t('尺寸', 'Size')}
        icon={<Resize size={16} />}
        open={designPanel === 'size'}
        onToggle={designToggle('size')}
      >
        {sizeFields}
      </ToolPanel>
    </>
  );
  // Deck settings, then the whole-draft tools once a draft exists. Open sheets span the row.
  const toolbar = (
    <div
      className={cx('ppt-toolbar', card && draft && 'ppt-toolbar--even')}
      role="group"
      aria-label={t('整稿工具', 'Deck tools')}
    >
      {designTools}
      {draft && current && usedContext && (
        <>
          <ThemeDesigner
            runtime={runtime}
            host={access}
            initialPage={page}
            disabled={outdated}
            samples={draft.slides.map((s) => {
              const chart = s.chart;
              const table =
                chart && allTables(usedContext).find((entry) => entry.id === chart.tableId);
              const data =
                table && chart && chartData(table, chart.category, chart.series, chart.type);
              return {
                title: s.title,
                detail:
                  s.subtitle ||
                  s.bullets?.[0] ||
                  s.columns?.[0]?.heading ||
                  s.steps?.[0]?.detail ||
                  s.metrics?.[0]?.label,
                values: data?.series[0].values
                  .flatMap((value, index) =>
                    value === null ? [] : [{ label: data.categories[index], value }],
                  )
                  .slice(0, 3),
              };
            })}
            onApply={(style) =>
              changeDesign(
                {
                  ...draft,
                  slides: draft.slides.map((s) => {
                    const { background: previousBackground, ...rest } = s;
                    return rest;
                  }),
                },
                { ...style, fill: { kind: 'solid', color: style.background } },
                'theme',
              )
            }
            onUndo={canUndo && undoDesign?.kind === 'theme' ? undoLastDesign : undefined}
          />
          <DraftLayout
            currentPage={page}
            size={previewSize}
            context={localPictures.withPictures(usedContext)}
            theme={deckTheme}
            art={art?.art}
            deck={draft}
            busy={busy || outdated}
            onApply={(next) => changeDesign(next, theme, 'layout')}
          />
          <DeckReview
            deck={draft}
            stray={strayIn}
            sourced={Boolean(redesign)}
            busy={busy}
            onSelect={(index) => {
              setPage(index);
              if (!card) {
                slidePicker.current?.focus();
                return;
              }
              // What to change is in the slide's fields; the keyboard stays by the slide.
              setFieldsOpen(true);
              requestAnimationFrame(() =>
                thumbStrip.current
                  ?.querySelector<HTMLButtonElement>('[aria-current="true"]')
                  ?.focus(),
              );
            }}
          />
          {canUndo && undoDesign?.kind === 'layout' && (
            <button className="text-button" disabled={busy} onClick={undoLastDesign}>
              {t('撤销布局优化', 'Undo layout optimization')}
            </button>
          )}
        </>
      )}
    </div>
  );
  // The shown slide, what its preview can't promise, and its fields: the page and the card
  // put them in different places.
  const accuracy = (
    <p className="field-help">
      {t(
        '预览按导出版式绘制；字体和自动缩小以 PowerPoint 为准。',
        'Drawn from the export layout. Fonts and automatic text shrinking follow PowerPoint.',
      )}
    </p>
  );
  const outdatedNote = outdated && (
    <MessageBar intent="warning">
      {t(
        '素材、要求或模型已变化。请重新生成后再导出，当前预览仍保留。',
        'Sources, instructions or model changed. Regenerate before exporting. The current preview is still available.',
      )}
    </MessageBar>
  );
  const slide = draft && current && usedContext && (
    <SlideCanvas
      page={current}
      index={page}
      total={draft.slides.length}
      context={previewContext!}
      theme={deckTheme}
      size={previewSize}
      art={artFor(current)}
      section={sectionNumber(draft.slides, page)}
      label={t(`第 ${page + 1} 页预览`, `Slide ${page + 1} preview`)}
      showProblems
      titleHeading
    />
  );
  const inspector = draft && current && usedContext && (
    <SlideInspector
      title={t(`修改第 ${page + 1} 页`, `Edit slide ${page + 1}`)}
      note={t('标题、备注、背景、顺序', 'Text, notes, background, order')}
      open={fieldsOpen}
      onOpen={setFieldsOpen}
    >
      <p className="ppt-inspector__layout">
        {t('版式：', 'Layout: ')}
        {LAYOUT_LABELS[current.layout]}
      </p>
      {findings.length > 0 && (
        <div className="ppt-findings">
          <h4>{t('检查结果', 'Review findings')}</h4>
          <ul>
            {findings.map((reason) => (
              <li key={reason}>{reason}</li>
            ))}
          </ul>
        </div>
      )}
      <SlideRefinement
        slides={draft.slides}
        page={current}
        index={page}
        runtime={runtime}
        disabled={outdated}
        onApply={(next) =>
          changeDesign(
            { ...draft, slides: draft.slides.map((s, i) => (i === page ? next : s)) },
            theme,
            'text',
          )
        }
      />
      {canUndo && undoDesign?.kind === 'text' && undoDesign.page === page && (
        <button className="text-button" disabled={busy} onClick={undoLastDesign}>
          {t('撤销本页优化', 'Undo slide refinement')}
        </button>
      )}
      <div className="ppt-inspector__fields">
        <label>
          {t('页面标题', 'Slide title')}
          <input
            value={current.title}
            maxLength={64}
            disabled={busy}
            onChange={(e) => updatePage({ title: e.target.value })}
          />
        </label>
        {(current.subtitle !== undefined ||
          ['cover', 'closing', 'statement', 'section'].includes(current.layout)) && (
          <label>
            {t('副标题', 'Subtitle')}
            <textarea
              value={current.subtitle ?? ''}
              maxLength={180}
              disabled={busy}
              rows={2}
              onChange={(e) => updatePage({ subtitle: e.target.value })}
            />
          </label>
        )}
        {current.bullets && (
          <label>
            {current.layout === 'agenda'
              ? t('目录项（每行一条）', 'Agenda items (one per line)')
              : t('要点（每行一条）', 'Bullets (one per line)')}
            <textarea
              value={current.bullets.join('\n')}
              disabled={busy}
              rows={5}
              onChange={(e) => updatePage({ bullets: e.target.value.split('\n') })}
            />
          </label>
        )}
        {current.columns?.map((c, i) => (
          <div key={i}>
            <label>
              {t(`第 ${i + 1} 栏标题`, `Column ${i + 1} heading`)}
              <input
                value={c.heading}
                maxLength={fieldLimits(current.layout).heading}
                disabled={busy}
                onChange={(e) =>
                  updatePage({
                    columns: current.columns!.map((v, n) =>
                      n === i ? { ...v, heading: e.target.value } : v,
                    ),
                  })
                }
              />
            </label>
            <label>
              {t('栏要点（每行一条）', 'Column bullets (one per line)')}
              <textarea
                value={c.bullets.join('\n')}
                disabled={busy}
                rows={3}
                onChange={(e) =>
                  updatePage({
                    columns: current.columns!.map((v, n) =>
                      n === i ? { ...v, bullets: e.target.value.split('\n') } : v,
                    ),
                  })
                }
              />
            </label>
          </div>
        ))}
        {current.layout === 'comparison' && current.columns && (
          <label>
            {t('推荐方案', 'Recommended option')}
            <select
              value={current.recommended === undefined ? '' : String(current.recommended)}
              disabled={busy}
              onChange={(e) =>
                updatePage({
                  recommended: e.target.value === '' ? undefined : Number(e.target.value),
                })
              }
            >
              <option value="">{t('无', 'None')}</option>
              {current.columns.map((_, i) => (
                <option key={i} value={String(i)}>
                  {t(`方案 ${i + 1}`, `Option ${i + 1}`)}
                </option>
              ))}
            </select>
          </label>
        )}
        {current.metrics?.map((m, i) => (
          <div className="ppt-field-grid" key={i}>
            {(['label', 'value', 'detail'] as const).map((k) => (
              <label key={k}>
                {k === 'label'
                  ? t('指标名称', 'Metric name')
                  : k === 'value'
                    ? t('指标值', 'Value')
                    : t('说明', 'Description')}
                <input
                  value={m[k]}
                  disabled={busy}
                  maxLength={k === 'value' ? 16 : k === 'label' ? 24 : 80}
                  onChange={(e) =>
                    updatePage({
                      metrics: current.metrics!.map((v, n) =>
                        n === i ? { ...v, [k]: e.target.value } : v,
                      ),
                    })
                  }
                />
              </label>
            ))}
          </div>
        ))}
        {current.steps?.map((s, i) => (
          <div key={i}>
            <label>
              {t('步骤 ', 'Step ')}
              {i + 1}
              <input
                value={s.title}
                maxLength={24}
                disabled={busy}
                onChange={(e) =>
                  updatePage({
                    steps: current.steps!.map((v, n) =>
                      n === i ? { ...v, title: e.target.value } : v,
                    ),
                  })
                }
              />
            </label>
            <label>
              {t('步骤说明', 'Step details')}
              <input
                value={s.detail}
                maxLength={80}
                disabled={busy}
                onChange={(e) =>
                  updatePage({
                    steps: current.steps!.map((v, n) =>
                      n === i ? { ...v, detail: e.target.value } : v,
                    ),
                  })
                }
              />
            </label>
          </div>
        ))}
        <label>
          {t('演讲备注', 'Speaker notes')}
          <textarea
            value={current.notes}
            maxLength={2500}
            disabled={busy}
            rows={4}
            onChange={(e) => updatePage({ notes: e.target.value })}
          />
        </label>
      </div>
      <p className="field-help">
        {t('来源：', 'Sources: ')}
        {current.sources
          .map((id) => usedContext.materials.find((m) => m.id === id)?.name)
          .join(t('、', ', ')) ||
          (redesign
            ? t(
                `原第 ${redesign.numbers.join('、')} 页`,
                `Original ${redesign.numbers.length > 1 ? 'slides' : 'slide'} ${redesign.numbers.join(', ')}`,
              )
            : t('未引用素材，需核实事实', 'No sources cited. Verify the facts.'))}
      </p>
      <details className="ppt-options">
        <summary>{t('本页背景', 'Slide background')}</summary>
        <fieldset className="ppt-tool-fields" disabled={busy}>
          <BackgroundPicker
            allowDefault
            fill={current.background}
            context={localPictures.withPictures(usedContext)}
            pickPicture={localPictures.pick}
            defaultColor={theme.background}
            onChange={(background) => updatePage({ background })}
          />
        </fieldset>
      </details>
      <details className="ppt-options">
        <summary>{t('调整页序或移除本页', 'Reorder or remove this slide')}</summary>
        <div className="button-row">
          {[-1, 1].map((direction) => (
            <button
              key={direction}
              className="secondary"
              aria-label={
                direction < 0 ? t('页面前移', 'Move slide up') : t('页面后移', 'Move slide down')
              }
              disabled={busy || page + direction < 0 || page + direction >= draft.slides.length}
              onClick={() => {
                const slides = [...draft.slides];
                [slides[page], slides[page + direction]] = [slides[page + direction], slides[page]];
                setDraft({ ...draft, slides });
                setPage(page + direction);
                setAppended(false);
                setConfirmAppend(false);
              }}
            >
              {direction < 0 ? <ArrowUp size={16} /> : <ArrowDown size={16} />}
              {direction < 0 ? t('前移', 'Move up') : t('后移', 'Move down')}
            </button>
          ))}
          <button
            className="secondary"
            aria-label={t('移除此页', 'Remove slide')}
            disabled={busy || draft.slides.length <= 1}
            onClick={() => {
              changeDesign(
                { ...draft, slides: draft.slides.filter((_, i) => i !== page) },
                theme,
                'remove',
              );
              setPage(Math.min(page, draft.slides.length - 2));
            }}
          >
            <Trash2 size={16} />
            {t('移除', 'Remove')}
          </button>
        </div>
      </details>
      {canUndo && undoDesign?.kind === 'remove' && (
        <button type="button" className="text-button" disabled={busy} onClick={undoLastDesign}>
          {t('撤销移除页面', 'Undo slide removal')}
        </button>
      )}
      {card && accuracy}
    </SlideInspector>
  );
  if (card) {
    // The plan until there is a deck, then the deck: its slide first.
    if (!draft || !slide)
      return frame({ empty: !plan, tools: toolbar, bar: planActions, children: slidePlan });
    const stage = (
      <div className="deck-stage">
        <div className="deck-preview">{slide}</div>
        {(!redesign || draft.slides.length > 1) && filmstrip}
        {redesign && usedContext && (
          <RedesignNotes
            check={redesignCheck(draft, usedContext, redesign, ...said)}
            left={redesign.left}
          />
        )}
        {!wide && toolbar}
      </div>
    );
    return (
      <SheetSlot.Provider value={wide ? sheetSlot : null}>
        {frame({
          // Slides that join a presentation have no title of their own as a file.
          heading: redesign ? undefined : (
            <DeckTitle
              heading
              label={t('文件标题', 'File title')}
              value={draft.title}
              disabled={busy}
              onChange={(title) => setDraft({ ...draft, title })}
            />
          ),
          tools: wide
            ? toolbar
            : mainAction?.id !== 'download' && (
                <IconButton
                  size="compact"
                  label={download.label}
                  icon={download.icon}
                  disabled={exportBlocked}
                  onClick={download.run}
                />
              ),
          bar,
          children: (
            <section
              className="deck-card"
              aria-label={
                redesign ? t('重做的页', 'Redesigned slides') : t('整稿预览', 'Deck preview')
              }
            >
              {outdatedNote}
              {wide && <div ref={setSheetSlot} className="deck-card__sheet" />}
              {wide ? (
                // The slide's column stays in view while the fields beside it scroll.
                <div className="deck-card__main">
                  <div className="deck-card__pinned">
                    {stage}
                    {foldedPlan}
                  </div>
                </div>
              ) : (
                stage
              )}
              {inspector}
              {!wide && foldedPlan}
            </section>
          ),
        })}
      </SheetSlot.Provider>
    );
  }
  return (
    <div className="ppt-flow">
      {toolbar}
      <section className="ppt-compose" aria-label={t('整稿生成要求', 'Presentation brief')}>
        {sources}
        <label className="field-label" htmlFor="deck-brief">
          {t('演示要求', 'Presentation brief')}
        </label>
        <textarea
          id="deck-brief"
          value={brief}
          maxLength={6000}
          disabled={busy}
          rows={5}
          placeholder={t(
            '例如：给管理层做 8 页季度经营汇报。根据目录中的报告与销售表，突出增长、风险和下季度行动；用图表呈现月度趋势。',
            'Example: Create an eight-slide quarterly review for management. Use the report and sales figures to show growth, risks and next steps.',
          )}
          onChange={(e) => setBrief(e.target.value)}
        />
        <label className="ppt-count">
          {t('页数', 'Slide count')}
          <input
            aria-label={t('生成页数', 'Number of slides')}
            type="number"
            min={2}
            max={20}
            value={countInput}
            disabled={busy}
            onChange={(e) => setCountInput(e.target.value)}
          />
        </label>
        {!validCount && (
          <p className="notice warning">
            {t('页数请输入 2–20 之间的整数。', 'Enter a whole number from 2 to 20.')}
          </p>
        )}
        <div className="button-row">
          <button
            type="button"
            className="primary"
            disabled={busy || !brief.trim() || !validCount}
            aria-describedby={!busy && !brief.trim() ? 'deck-generate-blocker' : undefined}
            onClick={() => void makePlan()}
          >
            <ListOrdered size={17} aria-hidden="true" />
            {t('规划页面', 'Plan slides')}
          </button>
          <button
            type="button"
            className="secondary"
            disabled={busy || !brief.trim() || !validCount}
            aria-describedby={!busy && !brief.trim() ? 'deck-generate-blocker' : undefined}
            onClick={() => void generate()}
          >
            <Sparkles size={17} />
            {draft ? t('重新生成整套 PPT', 'Regenerate deck') : t('生成整套 PPT', 'Generate deck')}
          </button>
        </div>
        {!busy && !brief.trim() && (
          <p id="deck-generate-blocker" className="generate-blocker">
            {t('先填写演示要求。', 'Enter a presentation brief first.')}
          </p>
        )}
        <p className="privacy-note">
          <ShieldCheck size={14} />
          {sentNote}
        </p>
        {/* Once a deck exists the flow has two columns; the plan stays with the brief. */}
        {foldedPlan}
      </section>
      {!plan && !draft && (
        <p className="ppt-empty">
          {t(
            '填写演示要求后，可先规划页面，或直接生成整套 PPT。',
            'Describe the deck, then plan the slides or generate the deck directly.',
          )}
        </p>
      )}
      {plan && !draft && slidePlan}
      {draft && current && usedContext && (
        <section className="ppt-result draft-preview" aria-label={t('整稿预览', 'Deck preview')}>
          <div className="deck-head">
            <div className="section-heading">
              <h2 ref={previewHeading} tabIndex={-1}>
                {t('整稿预览', 'Deck preview')}
              </h2>
              <span>
                {t(`${draft.slides.length} 页`, englishCount(draft.slides.length, 'slide'))}
              </span>
            </div>
            {outdatedNote}
            <label className="field-label">
              {t('文件标题', 'File title')}
              <input
                value={draft.title}
                maxLength={100}
                disabled={busy}
                onChange={(e) => setDraft({ ...draft, title: e.target.value })}
              />
            </label>
          </div>
          <div className="deck-stage">
            {!wide && filmstrip}
            <div className="deck-preview">{slide}</div>
            <div className="page-picker">
              <label>
                {t('预览页面', 'Preview slide')}
                <select
                  ref={slidePicker}
                  value={page}
                  disabled={busy}
                  onChange={(e) => setPage(Number(e.target.value))}
                >
                  {draft.slides.map((s, i) => (
                    <option key={i} value={i}>
                      {i + 1}. {s.title}
                    </option>
                  ))}
                </select>
              </label>
              <div className="button-row">
                <button
                  type="button"
                  className="icon-button"
                  disabled={busy || page === 0}
                  aria-label={t('上一页', 'Previous slide')}
                  title={t('上一页', 'Previous slide')}
                  onClick={() => setPage(page - 1)}
                >
                  <ChevronLeft size={17} />
                </button>
                <button
                  type="button"
                  className="icon-button"
                  disabled={busy || page + 1 >= draft.slides.length}
                  aria-label={t('下一页', 'Next slide')}
                  title={t('下一页', 'Next slide')}
                  onClick={() => setPage(page + 1)}
                >
                  <ChevronRight size={17} />
                </button>
              </div>
            </div>
            {accuracy}
            {wide && filmstrip}
          </div>
          {inspector}
          <section className="deck-refine" aria-labelledby="draft-deck-tools-heading">
            <h3 id="draft-deck-tools-heading">{t('调整整份草稿', 'Refine the whole draft')}</h3>
            <EditingConversation
              id="deck-conversation"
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
          </section>
          {bar && <InsertBar {...bar} />}
        </section>
      )}
    </div>
  );
}
