import { checkFigures, extractFigures, type FigureCheck } from '../core/figures';
import { redesignCount } from '../core/intent';
import type { ChatMessage } from '../core/types';
import { t } from '../i18n';
import { allTables, deckSystem, parseDeck, type ParsedDeck } from './content';
import { materialMessages } from './materials';
import { isSlideFooter, joiningLook } from './slide-look';
import { plainTable, sourceText, textTablesRuleFor, withTextTables } from './text-data';
import type {
  DeckContent,
  DeckSlide,
  Material,
  MaterialContext,
  MaterialTable,
  PageSize,
  PresentationSnapshot,
  PresentationTheme,
  ShapeState,
  SlideDetails,
} from './types';
import { text } from './validation';

// Slides made again: what the model is given of the ones read, how its answer is read, and what
// became of their figures. The original slides are never changed; the new ones join them.

/** How many slides one redesign reads, and how many it may make of each and in all. */
export const REDESIGN_LIMITS = { slides: 5, perSlide: 3, pages: 10 };
/** The source the original slides are. It is never cited: it is the slide itself. */
export const SLIDES_SOURCE = 'slides';

export const TOO_MANY_SLIDES = '一次最多重做 5 页。请少选几页后再发送。';
export const NOTHING_TO_REDESIGN =
  '选中的页没有可读取的文字，图片和图表里的内容无法读取。请选中有文字的页后再发送。';

interface OldObject {
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  size?: number;
  bold?: true;
}
interface OldSlide {
  number: number;
  title: string;
  /** Its text boxes, in reading order. Places are in points. */
  objects: OldObject[];
}
type Kind = 'picture' | 'chart' | 'table' | 'smartArt' | 'group' | 'media';
type LeftBehind = Partial<Record<Kind, number>>;

/** What slides made again start from. */
export interface Redesign {
  /** The read itself: a desktop window knows by it which presentation it was. */
  read: PresentationSnapshot;
  /** The slides as one source: their words, to check figures against, and their tables. */
  source: Material;
  slides: OldSlide[];
  /** The new slides go in after this one, the last of those read. */
  after: { id: string; index: number };
  /** The slides read, by number. */
  numbers: number[];
  /** What the new slides won't have, by kind. */
  left: LeftBehind;
  theme: PresentationTheme;
  size?: PageSize;
  /** The number of slides asked for. Without it, as few as the content needs, up to `most`. */
  count?: number;
  most: number;
}

// The names Office.js, PowerPoint for Mac and Windows give a shape's kind, in this order: a
// SmartArt graphic is no picture.
const KINDS: [Kind, RegExp][] = [
  ['smartArt', /smart ?art|diagram|^(?:21|24)$/i],
  ['table', /table|^19$/i],
  ['chart', /chart|^3$/i],
  ['group', /group|^6$/i],
  ['media', /media|video|^16$/i],
  ['picture', /picture|image|graphic|3d ?model|^(?:11|13|28|29|30|31)$/i],
];

/** Shapes from the top, and within a row from the left. */
function inReadingOrder(shapes: ShapeState[]): ShapeState[] {
  const rows: ShapeState[][] = [];
  for (const shape of [...shapes].sort((a, b) => a.top - b.top)) {
    const row = rows[rows.length - 1];
    if (row && shape.top < row[0].top + 10) row.push(shape);
    else rows.push([shape]);
  }
  return rows.flatMap((row) => row.sort((a, b) => a.left - b.left));
}

function oldObject(shape: ShapeState): OldObject {
  const [left, top, width, height] = [shape.left, shape.top, shape.width, shape.height].map(
    Math.round,
  );
  const size = shape.font?.size;
  return {
    text: shape.text!.trim(),
    left,
    top,
    width,
    height,
    ...(size && { size: Math.round(size) }),
    ...(shape.font?.bold && { bold: true as const }),
  };
}

/**
 * A table on a slide, its first row as the headers and its numbers as a chart takes them. One too
 * big for a slide's worth of data is left behind.
 */
function oldTable(rows: string[][], number: number, index: number): MaterialTable | undefined {
  const [headers, ...rest] = rows.map((row) =>
    row.map((cell) =>
      String(cell ?? '')
        .replace(/\s+/g, ' ')
        .trim(),
    ),
  );
  if (!headers?.length || rows.length > 40 || headers.length > 12) return undefined;
  if (![headers, ...rest].flat().some(Boolean)) return undefined;
  const name = t(`第 ${number} 页的表格`, `Table on slide ${number}`);
  return plainTable({
    id: `slide-${number}-table-${index}`,
    name: index > 1 ? `${name} ${index}` : name,
    headers: headers.map(
      (header, i) => header || (i ? t(`第 ${i + 1} 列`, `Column ${i + 1}`) : t('分类', 'Category')),
    ),
    rows: rest.map((row) => headers.map((_, i) => row[i] || null)),
  });
}

/**
 * What to make again, from the slides read: `words` say how many to make of them, `base` is the
 * look to fall back on, and `details` what the read itself leaves out.
 */
export const kindOf = ({ type }: ShapeState): Kind | undefined =>
  KINDS.find(([, names]) => names.test(type))?.[0];

/** What slides hold: their texts, their tables, and how many objects that can't be read. */
export function contentsOf(
  { slides, size }: Pick<PresentationSnapshot, 'slides' | 'size'>,
  details?: SlideDetails,
) {
  const left: LeftBehind = {};
  const tables: MaterialTable[] = [];
  const said: string[] = [];
  const old = slides.map((slide): OldSlide => {
    const number = slide.index + 1;
    const shapes = slide.shapes.filter((shape) => shape.text?.trim());
    const words = inReadingOrder(shapes.filter((shape) => !isSlideFooter(shape, size)));
    said.push(...words.map((shape) => shape.text!.trim()));
    let index = 0;
    const given = new Set<string>();
    for (const { slideId, shapeId, rows } of details?.tables ?? []) {
      const table = slideId === slide.id ? oldTable(rows, number, index + 1) : undefined;
      if (!table) continue;
      index++;
      given.add(shapeId);
      tables.push(table);
      said.push(...rows.map((row) => row.join(' ')));
    }
    for (const shape of slide.shapes) {
      if (shape.text?.trim() || given.has(shape.id)) continue;
      const kind = kindOf(shape);
      if (kind) left[kind] = (left[kind] ?? 0) + 1;
    }
    return { number, title: slide.title.trim(), objects: words.map(oldObject) };
  });
  const source: Material = {
    id: SLIDES_SOURCE,
    name: t('原页', 'The original slides'),
    kind: 'presentation',
    text: said.join('\n'),
    tables,
  };
  return { source, slides: old, left };
}

export function redesignOf(
  snapshot: PresentationSnapshot,
  words: string,
  base: PresentationTheme,
  details?: SlideDetails,
): Redesign {
  const { slides, size } = snapshot;
  if (slides.length > REDESIGN_LIMITS.slides) throw new Error(TOO_MANY_SLIDES);
  const { source, slides: old, left } = contentsOf(snapshot, details);
  if (!source.text) throw new Error(NOTHING_TO_REDESIGN);
  const last = slides.reduce((a, b) => (b.index > a.index ? b : a));
  // 每页拆成两页 is two for each.
  const asked =
    (redesignCount(words) ?? 0) * (/各|分别|每|\beach\b/i.test(words) ? slides.length : 1);
  return {
    read: snapshot,
    source,
    slides: old,
    after: { id: last.id, index: last.index },
    numbers: slides.map(({ index }) => index + 1).sort((a, b) => a - b),
    left,
    theme: joiningLook(slides, base, details?.colors, size),
    ...(size && { size }),
    count: asked ? Math.min(asked, REDESIGN_LIMITS.pages) : undefined,
    most: Math.min(slides.length * REDESIGN_LIMITS.perSlide, REDESIGN_LIMITS.pages),
  };
}

/** A reply to the slides as they stand: its words, and how many there are. */
export interface RedesignReply {
  said: string;
  pages: number;
}

/** How many slides to make, exactly or at most: the last to say a number is right. */
function pagesFor({ count, most }: Redesign, reply?: RedesignReply) {
  if (!reply) return { exact: count, most };
  const asked = redesignCount(reply.said);
  if (asked) return { exact: Math.min(asked, REDESIGN_LIMITS.pages), most };
  // A reply about something else keeps the slides there are, and may give one its own.
  const more = Math.max(most, reply.pages + 1);
  return { exact: undefined, most: Math.min(more, REDESIGN_LIMITS.pages) };
}

function rules(exact: number | undefined, originals: number): string {
  // Several slides are several points; one may take what it needs.
  const [zh, en] = exact
    ? [
        '按要求的页数拆分或合并，每页讲一个重点，重要的在前。',
        'Split or merge to the number of slides asked for, one point per slide, the most important first.',
      ]
    : originals > 1
      ? [
          '每一页原页分别重做，保持原来的顺序，除非要求合并；某一页讲不完时再拆开，每页讲一个重点。',
          'Redesign each original on its own, in the same order, unless asked to merge them. Split one only when it holds too much, one point per slide.',
        ]
      : [
          '一页能清楚讲完就只做一页；讲不完时按信息层次拆开，每页讲一个重点，重要的在前，不为凑页数拆分。',
          'Make one slide when it can say everything clearly. Otherwise split by topic, one point per slide, the most important first; never split just to fill slides.',
        ];
  return t(
    `\n这次是重做已有的幻灯片，不是写新的演示稿。request.slides 是原页：objects 是页面上的文字，带位置、大小和字号（单位为磅），位置相近的文字属于同一组，例如数值和它的名称；原页上的表格在 id 为 slides 的素材里。
只用原页、request.instruction 和其他素材里的内容。原页的结论和每一个数字、单位、时间都要保留在页面上，照原文写，不换算、不估算、不合计；重复的内容只写一次；排不下的说明文字放进 notes，数字不要只放在 notes。
${zh}
title 写这一页的结论；原标题已经说出结论就沿用。不使用 cover、closing、agenda、section。
文字使用原页的语言，除非要求另有说明。
可以比较或随时间变化的数字画成图表，原页文字里的数字也一样。既有关键数字又有图表数据时用 dashboard 放在同一页：metrics 2–4 项（说明不超过 20 个汉字或 35 个英文字符，可以省略），chart 与 chart 版式相同，可选 bullets 最多 3 条，每条不超过 30 个汉字或 50 个英文字符。没有图表数据时用 metrics、comparison、process、twoColumn 等最合适的版式，尽量不用 bullets。
页码、日期、页脚和“请核对”之类的提示不要写进页面。sources 只填其他素材的 ID，不填 slides。`,
    `\nThis time, redesign slides that exist instead of writing a new deck. request.slides holds the originals: objects are the text on each slide with its position, size and font size in points; text that stands close together belongs together, such as a figure and its label. Tables on the originals are in the material with id slides.
Use only what is on the originals, in request.instruction and in the other materials. Keep the original's conclusion and every number, unit and date on the slides, as written: never convert, estimate or add up. Write repeated content once. Wording that does not fit goes into notes, but never put a number only in notes.
${en}
The title states the slide's point; keep the original title if it already does. Do not use cover, closing, agenda or section.
Write in the language of the originals unless the request says otherwise.
Turn numbers that compare or change over time into a chart, numbers in the originals' text too. When there are both key figures and data for a chart, put them on one slide with dashboard: 2–4 metrics (detail up to about 20 Chinese or 35 English characters, optional), chart as in the chart layout, and optional bullets, at most 3 of up to about 30 Chinese or 50 English characters. Without data for a chart, use the layout that fits best, such as metrics, comparison, process or twoColumn, and avoid bullets where you can.
Leave out page numbers, dates, footers and reminders to verify. In sources, list only the IDs of other materials, never slides.`,
  );
}

/** Asks for the slides made again, or, with a reply to them, for the next version. */
export function redesignMessages(
  context: MaterialContext,
  brief: string,
  redesign: Redesign,
  reply?: RedesignReply,
): ChatMessage[] {
  const { exact, most } = pagesFor(redesign, reply);
  const instruction = text(brief.trim(), 6000, t('要求', 'Request'), true);
  return materialMessages(
    {
      ...context,
      // Its words go once, with their places.
      materials: context.materials.map((material) =>
        material.id === SLIDES_SOURCE ? { ...material, text: '' } : material,
      ),
    },
    (exact ? deckSystem(exact) : deckSystem(reply ? 1 : redesign.slides.length, most)) +
      rules(exact, redesign.slides.length) +
      textTablesRuleFor(context, brief, reply?.said ?? ''),
    { ...(instruction && { instruction }), slides: redesign.slides },
  );
}

/** Reads the slides made again. One in the style of a deck's cover or agenda is still a slide. */
export function parseRedesign(
  raw: string,
  context: MaterialContext,
  redesign: Redesign,
  reply?: RedesignReply,
): ParsedDeck {
  const { exact, most } = pagesFor(redesign, reply);
  const deck = parseDeck(raw, context, exact);
  if (deck.slides.length > most && !exact)
    throw new Error(
      t(
        `最多 ${most} 页，模型返回了 ${deck.slides.length} 页。请重试，或说明要几页。`,
        `The model returned ${deck.slides.length} slides; the most here is ${most}. Try again, or say how many you want.`,
      ),
    );
  return {
    ...deck,
    slides: deck.slides.map((slide): DeckSlide => ({
      ...slide,
      layout: ['cover', 'section', 'closing'].includes(slide.layout)
        ? 'statement'
        : slide.layout === 'agenda'
          ? 'bullets'
          : slide.layout,
      sources: slide.sources.filter((id) => id !== SLIDES_SOURCE),
    })),
  };
}

/** Everything a slide shows, its chart and table too, but not its notes. */
function shownText(slide: DeckSlide, tables: MaterialTable[]): string {
  const { chart } = slide;
  const charted = chart && tables.find(({ id }) => id === chart.tableId);
  const listed = tables.find(({ id }) => id === slide.tableId);
  const columns = chart ? [chart.category, ...chart.series] : [];
  return [
    slide.title,
    slide.subtitle,
    ...(slide.bullets ?? []),
    ...(slide.columns ?? []).flatMap(({ heading, bullets }) => [heading, ...bullets]),
    ...(slide.metrics ?? []).flatMap(({ value, label, detail }) => [value, label, detail]),
    ...(slide.steps ?? []).flatMap(({ title, detail }) => [title, detail]),
    chart?.unit,
    ...(charted ? [charted.headers, ...charted.rows] : []).flatMap((row) =>
      columns.map((column) => row[column]),
    ),
    ...(listed ? [listed.headers, ...listed.rows].flat() : []),
  ]
    .filter((value) => value !== undefined && value !== null)
    .join('\n');
}

export interface RedesignCheck extends FigureCheck {
  /** Figures of the original that only the notes have now. */
  inNotes: string[];
}

/** What became of the originals' figures, and which are new. `said` is the person's own words. */
export function redesignCheck(
  deck: DeckContent & { tables?: MaterialTable[] },
  context: MaterialContext,
  redesign: Redesign,
  ...said: string[]
): RedesignCheck {
  const tables = allTables(withTextTables(context, deck.tables));
  const slides = deck.slides.map((slide) => shownText(slide, tables)).join('\n');
  const notes = deck.slides.map((slide) => slide.notes).join('\n');
  const check = checkFigures({
    result: `${slides}\n${notes}`,
    source: redesign.source.text,
    reference: [
      sourceText(context, ...said),
      JSON.stringify(allTables(context).map(({ headers, rows }) => [headers, rows])),
    ].join('\n'),
    keep: true,
  });
  const onSlides = new Set(extractFigures(slides).map(({ key }) => key));
  const inNotes = new Set(extractFigures(notes).map(({ key }) => key));
  return {
    ...check,
    inNotes: extractFigures(redesign.source.text)
      .filter(({ key }) => !onSlides.has(key) && inNotes.has(key))
      .map(({ shown }) => shown),
  };
}

/** What the originals have that the new slides don't, to copy across by hand. */
export function leftNote(left: LeftBehind): string | undefined {
  const names: Record<Kind, (n: number) => string> = {
    picture: (n) => t(`${n} 张图片`, n === 1 ? '1 picture' : `${n} pictures`),
    chart: (n) => t(`${n} 个图表`, n === 1 ? '1 chart' : `${n} charts`),
    table: (n) => t(`${n} 个表格`, n === 1 ? '1 table' : `${n} tables`),
    smartArt: (n) => t(`${n} 个 SmartArt`, n === 1 ? '1 SmartArt' : `${n} SmartArt graphics`),
    group: (n) => t(`${n} 个组合`, n === 1 ? '1 group' : `${n} groups`),
    media: (n) => t(`${n} 个音视频`, n === 1 ? '1 media file' : `${n} media files`),
  };
  const kinds = (Object.keys(names) as Kind[]).filter((kind) => left[kind]);
  if (!kinds.length) return undefined;
  const items = kinds.map((kind) => names[kind](left[kind]!));
  const last = items.pop()!;
  const list = items.length ? items.join(t('、', ', ')) + t('和 ', ' and ') + last : last;
  const one = kinds.length === 1 && left[kinds[0]] === 1;
  return t(
    `原页的 ${list}没有带过来，需要时从原页复制。`,
    `Not carried over: ${list}. Copy ${one ? 'it' : 'them'} from the original if you need ${one ? 'it' : 'them'}.`,
  );
}

/** The browser demo's slide, made again: a fixed answer that uses its own words. */
export function demoRedesign(): string {
  return JSON.stringify({
    title: t('季度业务回顾', 'Quarterly business review'),
    slides: [
      {
        title: t('客户响应时间缩短到 8 小时', 'Customer response time is down to 8 hours'),
        layout: 'dashboard',
        metrics: [
          {
            label: t('客户响应时间', 'Response time'),
            value: t('8 小时', '8 hours'),
            detail: t('原来 24 小时', 'Was 24 hours'),
          },
          {
            label: t('新版入门指南', 'Onboarding guide'),
            value: t('已上线', 'Live'),
            detail: '',
          },
        ],
        chart: {
          type: 'column',
          tableId: 'text-1',
          category: 0,
          series: [1],
          unit: t('小时', 'hours'),
        },
        bullets: [t('接下来优化跨团队协作流程', 'Next, improve cross-team handovers')],
        notes: t('固定演示内容，未调用模型。', 'Fixed demo content. No model was called.'),
        sources: [],
      },
    ],
    tables: [
      {
        id: 'text-1',
        name: t('客户响应时间', 'Response time'),
        headers: [t('时间', 'When'), t('客户响应时间', 'Response time')],
        rows: [
          [t('之前', 'Before'), 24],
          [t('现在', 'Now'), 8],
        ],
      },
    ],
  });
}
