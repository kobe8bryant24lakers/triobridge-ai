import { uiMessage } from '../i18n-errors';
import { t } from '../i18n';
import {
  inBreaksOf,
  missing,
  nothingTaken,
  outcome,
  shapeOf,
  stillApplies,
} from '../presentation/apply-check';
import type {
  AppliedEdit,
  EditProposal,
  NewText,
  PresentationAccess,
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapePatch,
  ShapeState,
  SlideBackground,
  SlideDetails,
} from '../presentation/types';
import { reorderedIds, UnsupportedEditError, validateEdit } from '../presentation/editing';
import { ownBackground, type OwnBackground } from '../presentation/package-background';
import { notesIn } from '../presentation/speaker-notes';

const supports = (version: string) =>
  Office.context.requirements.isSetSupported('PowerPointApi', version);
const textTypes = new Set(['TextBox', 'GeometricShape', 'Placeholder']);
// What has a fill of its own, and what has only a line: a picture's border, or a line itself.
// The parts of a table, a chart or a group have theirs.
const PLAIN = ['TextBox', 'GeometricShape'];
const FILLED = [...PLAIN, 'Placeholder', 'Freeform', 'Callout'];
const LINED = [...FILLED, 'Line', 'Image'];
const round = (n: number) => Math.round(n * 100) / 100;

async function loadInsertTarget(
  ctx: PowerPoint.RequestContext,
  position?: 'selected',
): Promise<PresentationInsertTarget> {
  if (!supports('1.10'))
    throw new Error('当前 Office 无法读取准确页面尺寸，请下载 PPT 后手动导入。');
  const slides = ctx.presentation.slides,
    pageSize = ctx.presentation.pageSetup;
  if (position && !supports('1.5'))
    throw Error(
      t('当前 Office 无法读取选中页。', 'This Office version cannot read the selected slide.'),
    );
  slides.load('items/id');
  pageSize.load('slideWidth,slideHeight');
  let selected: PowerPoint.SlideScopedCollection | undefined;
  const hint = t(
    '请在 PowerPoint 的缩略图中只选中一页，再插入。',
    'Select exactly one slide in the PowerPoint thumbnail pane and try again.',
  );
  try {
    if (position) {
      selected = ctx.presentation.getSelectedSlides();
      selected.load('items/id');
    }
    await ctx.sync();
  } catch (error) {
    if (position) throw Error(hint);
    throw error;
  }
  if (slides.items.length > 500) throw new Error('演示稿超过 500 页，请拆分后再插入。');
  const slideIds = slides.items.map((slide) => slide.id);
  if (position && !slideIds.length)
    throw Error(
      t(
        '当前演示稿没有页面。可选择「插入当前演示稿末尾」。',
        'This presentation is empty. Choose Append to current deck.',
      ),
    );
  const anchor = selected?.items.length === 1 ? selected.items[0].id : undefined;
  if (position && (!anchor || !slideIds.includes(anchor))) throw Error(hint);
  return {
    slideIds,
    ...(anchor ? { afterSlideId: anchor } : {}),
    size: { width: pageSize.slideWidth, height: pageSize.slideHeight },
  };
}

function loadSelection(ctx: PowerPoint.RequestContext) {
  const slides = ctx.presentation.getSelectedSlides();
  slides.load('items/id');
  const shapes = ctx.presentation.getSelectedShapes();
  shapes.load('items/id');
  return { slides, shapes };
}

/** How many slides are asked for in one go, so that a whole deck is no single huge request. */
const SLIDES_AT_ONCE = 25;

/** The text PowerPoint calls selected, when there is one object it can be in. */
async function selectedText(
  ctx: PowerPoint.RequestContext,
  { shapes }: ReturnType<typeof loadSelection>,
): Promise<string | undefined> {
  if (shapes.items.length !== 1) return undefined;
  try {
    const text = ctx.presentation.getSelectedTextRangeOrNullObject();
    text.load('text');
    await ctx.sync();
    return text.isNullObject ? undefined : text.text;
  } catch {
    return undefined;
  }
}

/**
 * Whether someone was typing in the one object that is selected. Selected by its border, a box
 * answers with all of its text; a cursor with the word it is in, or with nothing. So less than
 * all of its words is typing, and without an answer the object counts as selected.
 */
function isTyping({ slides, selectedShapeIds: [id] }: PresentationSnapshot, text?: string) {
  const all = slides.flatMap(({ shapes }) => shapes).find((shape) => shape.id === id)?.text;
  const words = (value: string) => value.replace(/\s/g, '');
  return text !== undefined && all !== undefined && words(text) !== words(all);
}

/** A color as #RRGGBB, or null for one PowerPoint names or doesn't have. */
const hex = (color: string | null | undefined) => {
  const digits = /^#?([0-9a-f]{6})$/i.exec(color ?? '')?.[1];
  return digits ? `#${digits.toUpperCase()}` : null;
};

/**
 * The fills and outlines of objects that have their own. What is fully transparent can't be seen,
 * so it is none. It is a step apart, because PowerPoint refuses the whole step when one object has
 * none: then only plain shapes and text boxes are asked, and without an answer the slides are read
 * without colors.
 */
async function readColors(ctx: PowerPoint.RequestContext, shapes: PowerPoint.Shape[]) {
  const colors = new Map<PowerPoint.Shape, Pick<ShapeState, 'fill' | 'line'>>();
  for (const types of [LINED, PLAIN]) {
    const asked = shapes.filter(({ type }) => types.includes(type));
    try {
      for (const shape of asked) {
        if (FILLED.includes(shape.type)) shape.fill.load('type,foregroundColor,transparency');
        shape.lineFormat.load('visible,color,transparency');
      }
      await ctx.sync();
      for (const shape of asked) {
        const { visible, color, transparency } = shape.lineFormat;
        const found: Pick<ShapeState, 'fill' | 'line'> = {
          line: visible === false || transparency === 1 ? 'none' : visible ? hex(color) : null,
        };
        if (FILLED.includes(shape.type)) {
          const { type, foregroundColor, transparency: clear } = shape.fill;
          const none = type === 'NoFill' || clear === 1;
          found.fill = none ? 'none' : type === 'Solid' ? hex(foregroundColor) : null;
        }
        colors.set(shape, found);
      }
      return colors;
    } catch {
      colors.clear();
    }
  }
  return colors;
}

async function readPresentation(
  scope: 'selected' | 'all',
  fixedIds?: string[],
  prior?: PresentationSnapshot,
) {
  if (!supports('1.4'))
    throw new Error(
      '当前 PowerPoint 版本无法读取页面对象，请更新 Office。仍可根据素材生成并下载 PPT。',
    );
  if (scope === 'selected' && !supports('1.5'))
    throw new Error('当前版本无法读取选中页，请改为整稿范围。');
  return PowerPoint.run(async (ctx) => {
    const all = ctx.presentation.slides;
    all.load('items/id');
    const selection = scope === 'selected' ? loadSelection(ctx) : null;
    const pageSize = supports('1.10') ? ctx.presentation.pageSetup : null;
    pageSize?.load('slideWidth,slideHeight');
    await ctx.sync();
    const slideIds = all.items.map((s) => s.id),
      ids = fixedIds || (selection ? selection.slides.items.map((s) => s.id) : slideIds);
    if (!ids.length) throw new Error('请在左侧缩略图中选中至少一页。');
    if (slideIds.length > 500) throw new Error('演示稿超过 500 页，请拆分后再编辑。');
    const wanted = new Set(ids);
    const slides = all.items.filter((s) => wanted.has(s.id));
    if (slides.length !== ids.length) throw new Error('目标页面已经删除，请重新读取。');
    const result: PresentationSnapshot = {
      scope,
      slideIds,
      size: pageSize ? { width: pageSize.slideWidth, height: pageSize.slideHeight } : null,
      selectedShapeIds: selection?.shapes.items.map((s) => s.id) || [],
      skipped: 0,
      slides: [],
    };
    const text = selection ? await selectedText(ctx, selection) : undefined;
    for (let at = 0; at < slides.length; at += SLIDES_AT_ONCE) {
      const read = await readSlides(ctx, slides.slice(at, at + SLIDES_AT_ONCE), result, prior);
      result.slides.push(...read.slides);
      result.skipped += read.skipped;
    }
    if (isTyping(result, text)) result.typing = true;
    return result;
  });
}

/** Reads a few slides with their backgrounds, objects and texts. */
async function readSlides(
  ctx: PowerPoint.RequestContext,
  slides: PowerPoint.Slide[],
  { slideIds, size }: Pick<PresentationSnapshot, 'slideIds' | 'size'>,
  prior?: PresentationSnapshot,
): Promise<Pick<PresentationSnapshot, 'slides' | 'skipped'>> {
  const backgrounds = new Map(
    slides
      .filter((s) => supports('1.10') && s.background)
      .map((s) => {
        const bg = s.background;
        bg.load('isMasterBackgroundFollowed');
        bg.fill.load('type');
        const solid = bg.fill.getSolidFillOrNullObject();
        solid.load('color,transparency');
        const image = bg.fill.getPictureOrTextureFillOrNullObject();
        image.load('transparency');
        return [s.id, { bg, solid, image }] as const;
      }),
  );
  slides.forEach((s) =>
    s.shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'),
  );
  await ctx.sync();
  const texts = slides.flatMap((s) => s.shapes.items.filter((sh) => textTypes.has(sh.type)));
  texts.forEach((s) => s.textFrame.load('hasText'));
  const placeholders = supports('1.8') ? texts.filter((s) => s.type === 'Placeholder') : [];
  placeholders.forEach((s) => s.placeholderFormat.load('type'));
  await ctx.sync();
  const filled = texts.filter((s) => s.textFrame.hasText);
  filled.forEach((s) => {
    s.textFrame.textRange.load('text');
    s.textFrame.textRange.font.load('name,size,color,bold');
    s.textFrame.textRange.paragraphFormat.load('horizontalAlignment');
  });
  await ctx.sync();
  const colors = await readColors(
    ctx,
    slides.flatMap((s) => s.shapes.items),
  );
  const height = size?.height || 540;
  let skipped = 0;
  const read = slides.map((slide) => {
    const shapes: ShapeState[] = slide.shapes.items.map((s) => {
      const shape: ShapeState = {
        id: s.id,
        name: s.name,
        type: s.type,
        left: round(s.left),
        top: round(s.top),
        width: round(s.width),
        height: round(s.height),
        ...colors.get(s),
      };
      if (filled.includes(s)) {
        const t = s.textFrame.textRange,
          placeholder = placeholders.includes(s) ? s.placeholderFormat.type : '';
        shape.text = t.text;
        shape.font = {
          name: t.font.name,
          size: t.font.size,
          color: t.font.color?.toUpperCase() || null,
          bold: t.font.bold,
        };
        shape.alignment = t.paragraphFormat.horizontalAlignment;
        shape.role =
          /Footer|Header|SlideNumber|Date/.test(placeholder) ||
          s.name === 'TrioBridge Footer' ||
          (s.top >= height * 0.88 && (t.font.size || 0) <= 14)
            ? 'footer'
            : /Title/.test(placeholder) ||
                s.name === 'TrioBridge Title' ||
                ((t.font.size || 0) >= 22 && s.top < height * 0.24)
              ? 'title'
              : 'body';
      } else if (['Group', 'Table', 'Chart', 'SmartArt'].includes(s.type)) skipped++;
      return shape;
    });
    const fill = backgrounds.get(slide.id);
    let background: SlideBackground | undefined;
    if (fill) {
      if (fill.bg.isMasterBackgroundFollowed) background = { kind: 'master' };
      else if (!fill.solid.isNullObject && !fill.solid.transparency)
        background = { kind: 'solid', color: fill.solid.color.toUpperCase() };
      else if (!fill.image.isNullObject)
        background = {
          kind: 'image',
          imageId: 'office:' + slide.id,
          transparency: Math.round(fill.image.transparency * 100),
        };
      else background = { kind: 'other', label: fill.bg.fill.type };
    }
    const index = slideIds.indexOf(slide.id);
    return {
      ...(background ? { background } : {}),
      id: slide.id,
      index,
      title:
        shapes.find((s) => s.role === 'title')?.text ||
        shapes.find((s) => s.text)?.text?.slice(0, 80) ||
        // Keep a synthetic title stable across interface-language changes during verification.
        prior?.slides.find((previous) => previous.id === slide.id)?.title ||
        t(`第 ${index + 1} 页`, `Slide ${index + 1}`),
      shapes,
    };
  });
  return { slides: read, skipped };
}

const ACCENTS = ['Accent1', 'Accent2', 'Accent3', 'Accent4', 'Accent5', 'Accent6'] as const;

/**
 * What the read above leaves out, for slides that are made again: the cells of their tables, and
 * the colours of their theme. What PowerPoint can't give is left out. Nothing is changed.
 */
async function readDetails(ids: string[]): Promise<SlideDetails> {
  const tables: SlideDetails['tables'] = [];
  await PowerPoint.run(async (ctx) => {
    const slides = ids.map((id) => ctx.presentation.slides.getItem(id));
    slides.forEach((slide) => slide.shapes.load('items/id,items/type'));
    await ctx.sync();
    const found = slides.flatMap((slide, i) =>
      slide.shapes.items
        .filter((shape) => shape.type === 'Table')
        .map((shape) => ({ slideId: ids[i], shape })),
    );
    // One at a time, so a table that can't be read doesn't take the others with it.
    for (const { slideId, shape } of found) {
      try {
        const table = shape.getTable();
        table.load('values');
        await ctx.sync();
        tables.push({ slideId, shapeId: shape.id, rows: table.values });
      } catch {
        // The card says that this table wasn't carried over.
      }
    }
  });
  if (!supports('1.10')) return { tables };
  try {
    return await PowerPoint.run(async (ctx) => {
      const scheme = ctx.presentation.slides.getItem(ids[0]).themeColorScheme;
      const accents = ACCENTS.map((name) => scheme.getThemeColor(name));
      const [light, dark] = (['Light1', 'Dark1'] as const).map((name) =>
        scheme.getThemeColor(name),
      );
      await ctx.sync();
      return {
        tables,
        colors: {
          accents: accents.map(({ value }) => value),
          light: light.value,
          dark: dark.value,
        },
      };
    });
  } catch {
    return { tables };
  }
}

// Only More tools needs a reusable selection after Apply. A changed or unavailable
// selection means the next edit needs a new read, even when the write was verified.
async function refreshSelection(
  verified: PresentationSnapshot,
): Promise<PresentationSnapshot | undefined> {
  try {
    return await PowerPoint.run(async (ctx) => {
      const selection = loadSelection(ctx);
      const { slides, shapes } = selection;
      await ctx.sync();
      const ids = new Set(verified.slides.map((slide) => slide.id));
      if (slides.items.length !== ids.size || slides.items.some((slide) => !ids.has(slide.id)))
        return;
      const now: PresentationSnapshot = {
        ...verified,
        scope: 'selected',
        selectedShapeIds: shapes.items.map((s) => s.id),
      };
      if (isTyping(now, await selectedText(ctx, selection))) now.typing = true;
      return now;
    });
  } catch {
    return;
  }
}

// Office.js can set a gradient type but has no color stops. Stretch a single row of
// pixels across the slide to match the left-to-right preview without adding a shape.
function gradientPicture(from: string, to: string) {
  const canvas = document.createElement('canvas');
  canvas.width = 256;
  canvas.height = 1;
  const context = canvas.getContext('2d');
  if (context) {
    // Canvas gradients can dither the end pixels. Use the exact reviewed RGB values.
    const row = context.createImageData(canvas.width, 1);
    for (let channel = 0; channel < 3; channel++) {
      const offset = 1 + channel * 2;
      const start = parseInt(from.slice(offset, offset + 2), 16);
      const end = parseInt(to.slice(offset, offset + 2), 16);
      for (let x = 0; x < canvas.width; x++) {
        row.data[4 * x + channel] = start + ((end - start) * x) / (canvas.width - 1);
      }
    }
    for (let i = 3; i < row.data.length; i += 4) row.data[i] = 255;
    context.putImageData(row, 0, 0);
    const png = canvas.toDataURL('image/png').split(',')[1];
    if (png) return png;
  }
  throw new UnsupportedEditError(
    t(
      '无法生成渐变背景。请改用纯色或打开 PPTX 工作副本。',
      'Could not render the gradient. Use a solid color or open a PPTX working copy.',
    ),
  );
}

/** Queues one object's changes. Its text is rewritten only where it differs from what is there. */
function queueChange(ctx: PowerPoint.RequestContext, patch: ShapePatch, current: ShapeState) {
  const shape = ctx.presentation.slides.getItem(patch.slideId).shapes.getItem(patch.shapeId);
  const values = Object.fromEntries(missing(patch, current)) as Partial<ShapePatch>;
  if (values.text !== undefined) {
    const before = current.text ?? '',
      text = inBreaksOf(before, values.text);
    // Preserve unaffected runs where possible instead of resetting the whole text frame.
    const most = Math.min(before.length, text.length);
    let start = 0,
      end = 0;
    while (start < most && before[start] === text[start]) start++;
    while (end < most - start && before[before.length - 1 - end] === text[text.length - 1 - end])
      end++;
    const replaced = before.length - start - end;
    if (replaced > 0)
      shape.textFrame.textRange.getSubstring(start, replaced).text = text.slice(
        start,
        text.length - end,
      );
    else shape.textFrame.textRange.text = text;
  }
  // Asked for only when needed: a picture has no text frame.
  const range = () => shape.textFrame.textRange;
  if (values.fontName !== undefined) range().font.name = values.fontName;
  if (values.fontSize !== undefined) range().font.size = values.fontSize;
  if (values.fontColor !== undefined) range().font.color = values.fontColor;
  if (values.bold !== undefined) range().font.bold = values.bold;
  if (values.alignment !== undefined)
    range().paragraphFormat.horizontalAlignment = values.alignment;
  // One that couldn't be seen may have been there, fully transparent.
  if (values.fillColor === 'none') shape.fill.clear();
  else if (values.fillColor !== undefined) {
    shape.fill.setSolidColor(values.fillColor);
    if (current.fill === 'none') shape.fill.transparency = 0;
  }
  if (values.lineColor === 'none') shape.lineFormat.visible = false;
  else if (values.lineColor !== undefined) {
    shape.lineFormat.visible = true;
    shape.lineFormat.color = values.lineColor;
    if (current.line === 'none') shape.lineFormat.transparency = 0;
  }
  for (const key of ['left', 'top', 'width', 'height'] as const)
    if (values[key] !== undefined) shape[key] = values[key];
}

type WrittenFill =
  | Extract<SlideBackground, { kind: 'master' | 'solid' }>
  | { kind: 'image'; imageBase64: string; transparency: number };

function queueFill(ctx: PowerPoint.RequestContext, id: string, fill: WrittenFill) {
  const { background } = ctx.presentation.slides.getItem(id);
  background.isMasterBackgroundFollowed = fill.kind === 'master';
  if (fill.kind === 'solid') background.fill.setSolidFill({ color: fill.color, transparency: 0 });
  if (fill.kind === 'image')
    background.fill.setPictureOrTextureFill({
      imageBase64: fill.imageBase64,
      transparency: fill.transparency / 100,
    });
}

const sameFill = (fill: WrittenFill, found: SlideBackground | undefined) =>
  found?.kind === fill.kind &&
  (fill.kind !== 'solid' || (found.kind === 'solid' && found.color === fill.color)) &&
  (fill.kind !== 'image' || (found.kind === 'image' && found.transparency === fill.transparency));

/**
 * Makes the changes that can be made, and says which couldn't be. The slides are read again, by
 * ID, before and after: by ID under the 'all' scope leaves out what PowerPoint has selected now,
 * which may have moved since Send.
 */
async function applyEdits(
  snapshot: PresentationSnapshot,
  input: EditProposal,
  images: Record<string, string> = {},
): Promise<AppliedEdit> {
  const proposal = validateEdit(input, snapshot);
  const fills = (proposal.actions || []).map((a): { id: string; fill: WrittenFill } => {
    if (a.kind !== 'background' || !supports('1.10'))
      throw new UnsupportedEditError(
        t('请在 PPTX 工作副本中应用这项编辑。', 'Open a PPTX working copy for this edit.'),
      );
    const fill =
      a.fill.kind === 'reference'
        ? snapshot.slides.find((s) => s.id === (a.fill as { sourceId: string }).sourceId)
            ?.background
        : a.fill;
    if (fill?.kind === 'master' || fill?.kind === 'solid') return { id: a.slideId, fill };
    if (fill?.kind === 'gradient' || fill?.kind === 'image') {
      const imageBase64 =
        fill.kind === 'gradient'
          ? gradientPicture(fill.from, fill.to)
          : images[fill.imageId]?.split(',').pop();
      if (imageBase64)
        return {
          id: a.slideId,
          fill: {
            kind: 'image' as const,
            imageBase64,
            transparency: fill.kind === 'gradient' ? 0 : fill.transparency,
          },
        };
    }
    throw new UnsupportedEditError(
      t('请在 PPTX 工作副本中复制此背景。', 'Open a PPTX working copy to copy this background.'),
    );
  });
  if (proposal.slideOrder && !supports('1.8'))
    throw new UnsupportedEditError('当前 PowerPoint 不支持页面重排，请更新 Office。');
  const order = proposal.slideOrder && reorderedIds(snapshot, proposal.slideOrder);
  const reviewed = snapshot.slides.map((s) => s.id);
  const before = await readPresentation('all', reviewed, snapshot);
  const { changes, left } = stillApplies(snapshot, before, proposal);
  const write = (
    now: PresentationSnapshot,
    part: { changes?: ShapePatch[]; fills?: typeof fills; order?: string[] },
  ) =>
    PowerPoint.run(async (ctx) => {
      for (const patch of part.changes ?? []) queueChange(ctx, patch, shapeOf(now, patch)!);
      for (const { id, fill } of part.fills ?? []) queueFill(ctx, id, fill);
      part.order?.forEach((id, index) => ctx.presentation.slides.getItem(id).moveTo(index));
      await ctx.sync();
    });
  let now: PresentationSnapshot;
  try {
    try {
      // All in one go, so that it is one step to undo.
      await write(before, { changes, fills, order });
    } catch {
      // PowerPoint stops at the first change it refuses. What is still missing goes one by one,
      // against what is there now, so that nothing is written twice.
      const halfway = await readPresentation('all', reviewed, snapshot);
      const attempt = (part: Parameters<typeof write>[1]) =>
        write(halfway, part).catch(() => undefined);
      for (const patch of changes) if (shapeOf(halfway, patch)) await attempt({ changes: [patch] });
      for (const fill of fills) await attempt({ fills: [fill] });
      if (order) await attempt({ order });
    }
    now = await readPresentation('all', reviewed);
    if (order && JSON.stringify(now.slideIds) !== JSON.stringify(order))
      throw new Error('页面顺序核对未通过。');
  } catch (error) {
    throw new Error(
      t(
        `Office 可能已应用部分改动，尚未确认全部成功。请检查页面，使用 Office 撤销或打开原稿备份；重新读取后再操作。${error instanceof Error && error.name !== 'RichApi.Error' ? ` ${error.message}` : ''}`,
        `Some changes may have been applied. Check the slides, use Undo or restore a backup, and read the presentation again before retrying.${error instanceof Error && error.name !== 'RichApi.Error' ? ` ${uiMessage(error.message)}` : ''}`,
      ),
    );
  }
  const made = outcome(changes, before, now);
  left.push(...made.left);
  for (const { id, fill } of fills)
    if (!sameFill(fill, now.slides.find((s) => s.id === id)?.background))
      left.push({ slideId: id, why: 'refused' });
  if (!order && left.length === proposal.changes.length + fills.length) throw nothingTaken();
  return {
    snapshot: snapshot.scope === 'selected' ? await refreshSelection(now) : now,
    left,
    differs: made.differs,
  };
}

/**
 * Puts a slide's own file after `after`, or at the front. It takes the design that is there, unless
 * the slide has another one, which comes along: it would look different without. In the design
 * there, PowerPoint drops what the slide has behind it. That is returned, to be set again; where it
 * can't be, the design comes along as well.
 */
function queueSlide(
  ctx: PowerPoint.RequestContext,
  file: string,
  master: string,
  after: { id: string; master: string } | undefined,
  all: { master: string }[],
): OwnBackground | undefined {
  const own = ownBackground(file);
  const bare = !own.fill && !own.plain && !own.special;
  const same =
    (after ? [after] : all).every((one) => one.master === master) &&
    (bare || (!own.special && supports('1.10')));
  const { useDestinationTheme, keepSourceFormatting } = PowerPoint.InsertSlideFormatting;
  ctx.presentation.insertSlidesFromBase64(file, {
    formatting: same ? useDestinationTheme : keepSourceFormatting,
    ...(after && { targetSlideId: after.id }),
  });
  return same && !bare ? own : undefined;
}
/** Sets what `queueSlide` returned on the slide that came of it. */
function queueBehind(ctx: PowerPoint.RequestContext, id: string, { fill, plain }: OwnBackground) {
  if (fill) queueFill(ctx, id, fill);
  if (plain) ctx.presentation.slides.getItem(id).background.areBackgroundGraphicsHidden = true;
}

/** An exact copy of a slide after another one, or at the front with null. */
const copySlide = (id: string, afterSlideId: string | null) =>
  PowerPoint.run(async (ctx) => {
    const { slides } = ctx.presentation;
    slides.load('items/id,items/slideMaster/id');
    const file = slides.getItem(id).exportAsBase64();
    await ctx.sync();
    const all = slides.items.map((slide) => ({ id: slide.id, master: slide.slideMaster.id }));
    const { master } = all.find((slide) => slide.id === id)!;
    const after = all.find((slide) => slide.id === afterSlideId);
    if (afterSlideId !== null && !after) throw new Error('目标页面已经删除，请重新读取。');
    const behind = queueSlide(ctx, file.value, master, after, all);
    await ctx.sync();
    if (!behind) return;
    slides.load('items/id');
    await ctx.sync();
    const made = slides.items.find((slide) => !all.some((one) => one.id === slide.id));
    if (made) queueBehind(ctx, made.id, behind);
    await ctx.sync();
  });

/** Puts text boxes on slides, above what is there. */
const writeTexts = (boxes: { slideId: string; box: NewText }[]) =>
  PowerPoint.run(async (ctx) => {
    for (const { slideId, box } of boxes) {
      const { left, top, width, height } = box;
      const { shapes } = ctx.presentation.slides.getItem(slideId);
      const shape = shapes.addTextBox(box.text, { left, top, width, height });
      shape.name = box.name;
      const { textFrame } = shape;
      textFrame.wordWrap = true;
      textFrame.autoSizeSetting = 'AutoSizeNone';
      const { font, paragraphFormat } = textFrame.textRange;
      if (box.fontName) font.name = box.fontName;
      font.size = box.fontSize;
      font.color = box.fontColor;
      if (box.bold !== undefined) font.bold = box.bold;
      paragraphFormat.horizontalAlignment = box.alignment;
    }
    await ctx.sync();
  });
/** Deletes objects, all of them or none: one that isn't there under its name any more stops it. */
const eraseShapes = (objects: { slideId: string; shapeId: string; name: string }[]) =>
  PowerPoint.run(async (ctx) => {
    const found = objects.map(({ slideId, shapeId, name }) => {
      const shape = ctx.presentation.slides.getItem(slideId).shapes.getItem(shapeId);
      shape.load('name');
      return { shape, name };
    });
    await ctx.sync();
    if (found.some(({ shape, name }) => shape.name !== name))
      throw new Error('对象已经变化，没有删除。请再试一次。');
    for (const { shape } of found) shape.delete();
    await ctx.sync();
  });

/** The speaker notes of slides. Office.js has no name for them, but the file of a slide has them. */
const readNotes = (ids: string[]) =>
  PowerPoint.run(async (ctx) => {
    const files = ids.map((id) => ctx.presentation.slides.getItem(id).exportAsBase64());
    await ctx.sync();
    const found = ids.map((id, i): [string, string] => [id, notesIn(files[i].value)]);
    return Object.fromEntries(found.filter(([, text]) => text));
  });

/** Takes slides out for good. */
const discardSlides = (ids: string[]) =>
  PowerPoint.run(async (ctx) => {
    for (const id of ids) ctx.presentation.slides.getItem(id).delete();
    await ctx.sync();
  });
/** Takes slides out after keeping a file of each, from which they can be put back. */
async function removeSlides(ids: string[]) {
  const order = await PowerPoint.run(async (ctx) => {
    const { slides } = ctx.presentation;
    slides.load('items/id,items/slideMaster/id');
    const files = ids.map((id) => slides.getItem(id).exportAsBase64());
    await ctx.sync();
    const all = slides.items.map((slide) => ({ id: slide.id, master: slide.slideMaster.id }));
    ids.forEach((id) => slides.getItem(id).delete());
    await ctx.sync();
    const file = new Map(ids.map((id, i) => [id, files[i].value]));
    return all.map((slide) => ({ ...slide, file: file.get(slide.id) }));
  });
  return async () => {
    const renamed: Record<string, string> = {};
    await PowerPoint.run(async (ctx) => {
      const { slides } = ctx.presentation;
      slides.load('items/id');
      await ctx.sync();
      let there = slides.items.map((slide) => slide.id);
      for (const [at, { id, master, file }] of order.entries()) {
        if (!file) continue;
        // After the nearest slide before it that is still there, or at the front.
        const before = order
          .slice(0, at)
          .reverse()
          .map((one) => ({ ...one, id: renamed[one.id] ?? one.id }));
        const after = before.find((one) => there.includes(one.id));
        const behind = queueSlide(ctx, file, master, after, order);
        await ctx.sync();
        slides.load('items/id');
        await ctx.sync();
        const now = slides.items.map((slide) => slide.id);
        const made = now.find((one) => !there.includes(one));
        renamed[id] = made ?? id;
        there = now;
        if (behind && made) {
          queueBehind(ctx, made, behind);
          await ctx.sync();
        }
      }
    });
    return renamed;
  };
}

async function backupPresentation(): Promise<Blob> {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 4 * 1024 * 1024 },
      async (result) => {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error('当前 Office 无法导出原稿，请使用“另存为”备份。'));
          return;
        }
        const file = result.value;
        try {
          if (file.size > 150_000_000)
            throw new Error('原稿超过 150 MB，请使用 Office“另存为”备份。');
          const slices: Uint8Array<ArrayBuffer>[] = [];
          for (let i = 0; i < file.sliceCount; i++)
            slices.push(
              await new Promise((ok, fail) =>
                file.getSliceAsync(i, (r) =>
                  r.status === Office.AsyncResultStatus.Succeeded
                    ? ok(new Uint8Array(r.value.data))
                    : fail(new Error('原稿备份读取失败，请使用 Office“另存为”。')),
                ),
              ),
            );
          resolve(
            new Blob(slices, {
              type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            }),
          );
        } catch (error) {
          reject(error);
        } finally {
          file.closeAsync();
        }
      },
    );
  });
}
export function createPresentationAccess(): PresentationAccess {
  return {
    capabilities: {
      backgrounds: supports('1.10'),
      gradient: supports('1.10') && 'picture',
      pictureBackground: supports('1.10'),
      read: supports('1.4'),
      selected: supports('1.5'),
      reorder: supports('1.8'),
      insert: supports('1.2') && supports('1.10'),
      create: supports('1.1'),
      thumbnail: supports('1.8'),
      backup: Office.context.requirements.isSetSupported('CompressedFile', '1.1'),
    },
    read: (scope) => readPresentation(scope),
    ...(supports('1.8') && {
      details: (_read: PresentationSnapshot, ids: string[]) => readDetails(ids),
      notes: (_read: PresentationSnapshot, ids: string[]) => readNotes(ids),
    }),
    focus: async (id, shape) => {
      if (supports('1.5'))
        await PowerPoint.run(async (ctx) => {
          ctx.presentation.setSelectedSlides([id]);
          if (shape) ctx.presentation.slides.getItem(id).setSelectedShapes([shape]);
          await ctx.sync();
        });
    },
    prepareInsert: (position) => PowerPoint.run((ctx) => loadInsertTarget(ctx, position)),
    apply: applyEdits,
    ...(supports('1.4') && { write: writeTexts, erase: eraseShapes }),
    ...(supports('1.2') && { discard: discardSlides }),
    ...(supports('1.8') && { copy: copySlide, remove: removeSlides }),
    create: async (base64) => {
      await PowerPoint.createPresentation(base64);
    },
    insert: async (base64, count, target, afterSlideId) => {
      if (!supports('1.2')) throw new Error('当前 Office 不支持插入整页，请下载后手动导入。');
      let started = false;
      try {
        await PowerPoint.run(async (ctx) => {
          const now = await loadInsertTarget(ctx, target.afterSlideId ? 'selected' : undefined);
          if (
            target.afterSlideId &&
            (target.afterSlideId !== now.afterSlideId ||
              (afterSlideId !== undefined && afterSlideId !== target.afterSlideId))
          )
            throw Error(
              t(
                '选中页已变化，尚未插入。请重新选择插入位置。',
                'The selected slide changed. Choose the insertion point again.',
              ),
            );
          if (
            JSON.stringify(target.slideIds) !== JSON.stringify(now.slideIds) ||
            target.size?.width !== now.size?.width ||
            target.size?.height !== now.size?.height
          )
            throw new Error('演示稿页序或尺寸已变化，尚未插入。请检查当前演示稿并更新预览。');
          const slides = ctx.presentation.slides;
          const before = now.slideIds;
          const anchor = target.afterSlideId ?? afterSlideId;
          const pos =
            anchor === undefined ? before.length : anchor === null ? 0 : before.indexOf(anchor) + 1;
          if (anchor && !pos) throw Error(t('插入位置已变化。', 'The insertion point changed.'));
          // Without a slide to go after, PowerPoint puts them at the front.
          ctx.presentation.insertSlidesFromBase64(base64, {
            formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
            ...(pos ? { targetSlideId: before[pos - 1] } : {}),
          });
          started = true;
          await ctx.sync();
          slides.load('items/id');
          await ctx.sync();
          const after = slides.items.map((s) => s.id);
          if (
            after.length !== before.length + count ||
            before.some((id, i) => after[i < pos ? i : i + count] !== id)
          )
            throw new Error('插入后的页数或位置核对未通过。');
        });
      } catch (error) {
        if (started)
          throw new Error(
            '插入未能确认全部成功，请检查演示稿中的插入位置，必要时使用 Office 撤销。不要直接重复插入。',
          );
        throw error;
      }
    },
    thumbnail: async (id) =>
      PowerPoint.run(async (ctx) => {
        const image = ctx.presentation.slides.getItem(id).getImageAsBase64({ width: 800 });
        await ctx.sync();
        return `data:image/png;base64,${image.value}`;
      }),
    backup: backupPresentation,
  };
}
