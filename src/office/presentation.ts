import { uiMessage } from '../i18n-errors';
import { t } from '../i18n';
import type {
  EditProposal,
  PresentationAccess,
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapeState,
  SlideBackground,
  SlideDetails,
} from '../presentation/types';
import {
  assertSnapshotUnchanged,
  originalValue,
  reorderedIds,
  UnsupportedEditError,
  validateEdit,
  PATCH_LABELS,
} from '../presentation/editing';

const supports = (version: string) =>
  Office.context.requirements.isSetSupported('PowerPointApi', version);
const textTypes = new Set(['TextBox', 'GeometricShape', 'Placeholder']);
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
    if (ids.length > 60 || slideIds.length > 500)
      throw new Error('一次最多读取 60 页，演示稿最多 500 页。请缩小选区或拆分演示稿。');
    const slides = all.items.filter((s) => ids.includes(s.id));
    if (slides.length !== ids.length) throw new Error('目标页面已经删除，请重新读取。');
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
    if (slides.reduce((n, s) => n + s.shapes.items.length, 0) > 1500)
      throw new Error('所选页超过 1,500 个对象，请缩小范围。');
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
    let skipped = 0;
    const result: PresentationSnapshot = {
      scope,
      slideIds,
      size: pageSize ? { width: pageSize.slideWidth, height: pageSize.slideHeight } : null,
      selectedShapeIds: selection?.shapes.items.map((s) => s.id) || [],
      skipped: 0,
      slides: slides.map((slide) => {
        const shapes: ShapeState[] = slide.shapes.items.map((s) => {
          const shape: ShapeState = {
            id: s.id,
            name: s.name,
            type: s.type,
            left: round(s.left),
            top: round(s.top),
            width: round(s.width),
            height: round(s.height),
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
              (s.top >= (pageSize?.slideHeight || 540) * 0.88 && (t.font.size || 0) <= 14)
                ? 'footer'
                : /Title/.test(placeholder) ||
                    s.name === 'TrioBridge Title' ||
                    ((t.font.size || 0) >= 22 && s.top < (pageSize?.slideHeight || 540) * 0.24)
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
        return {
          ...(background ? { background } : {}),
          id: slide.id,
          index: slideIds.indexOf(slide.id),
          title:
            shapes.find((s) => s.role === 'title')?.text ||
            shapes.find((s) => s.text)?.text?.slice(0, 80) ||
            // Keep a synthetic title stable across interface-language changes during verification.
            prior?.slides.find((previous) => previous.id === slide.id)?.title ||
            t(`第 ${slideIds.indexOf(slide.id) + 1} 页`, `Slide ${slideIds.indexOf(slide.id) + 1}`),
          shapes,
        };
      }),
    };
    result.skipped = skipped;
    if (JSON.stringify(result).length > 150_000) throw new Error('所选页面内容过多，请缩小范围。');
    return result;
  });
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
): Promise<PresentationSnapshot | void> {
  try {
    return await PowerPoint.run(async (ctx) => {
      const { slides, shapes } = loadSelection(ctx);
      await ctx.sync();
      const ids = new Set(verified.slides.map((slide) => slide.id));
      if (slides.items.length !== ids.size || slides.items.some((slide) => !ids.has(slide.id)))
        return;
      return {
        ...verified,
        scope: 'selected' as const,
        selectedShapeIds: shapes.items.map((s) => s.id),
      };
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

async function applyEdits(
  snapshot: PresentationSnapshot,
  input: EditProposal,
  images: Record<string, string> = {},
) {
  const proposal = validateEdit(input, snapshot);
  const fills = (proposal.actions || []).map((a) => {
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
  // Before any writes, re-read the slides the proposal was made from, by ID: every object with
  // its style, geometry and text, and the deck's page order and size. Reading them by ID under
  // the 'all' scope leaves out what PowerPoint has selected now, which may have moved since Send.
  const reviewed = snapshot.slides.map((s) => s.id);
  assertSnapshotUnchanged(snapshot, await readPresentation('all', reviewed, snapshot));
  let started = false;
  try {
    await PowerPoint.run(async (ctx) => {
      for (const patch of proposal.changes) {
        const shape = ctx.presentation.slides.getItem(patch.slideId).shapes.getItem(patch.shapeId);
        if (patch.text !== undefined) {
          const before = snapshot.slides
            .find((s) => s.id === patch.slideId)!
            .shapes.find((s) => s.id === patch.shapeId)!.text!;
          // Preserve unaffected runs where possible instead of resetting the whole text frame.
          let start = 0,
            end = 0;
          while (
            start < Math.min(before.length, patch.text.length) &&
            before[start] === patch.text[start]
          )
            start++;
          while (
            end < Math.min(before.length, patch.text.length) - start &&
            before[before.length - 1 - end] === patch.text[patch.text.length - 1 - end]
          )
            end++;
          if (before.length - start - end > 0)
            shape.textFrame.textRange.getSubstring(start, before.length - start - end).text =
              patch.text.slice(start, patch.text.length - end);
          else shape.textFrame.textRange.text = patch.text;
        }
        if (patch.fontName !== undefined) shape.textFrame.textRange.font.name = patch.fontName;
        if (patch.fontSize !== undefined) shape.textFrame.textRange.font.size = patch.fontSize;
        if (patch.fontColor !== undefined) shape.textFrame.textRange.font.color = patch.fontColor;
        if (patch.bold !== undefined) shape.textFrame.textRange.font.bold = patch.bold;
        if (patch.alignment !== undefined)
          shape.textFrame.textRange.paragraphFormat.horizontalAlignment = patch.alignment;
        for (const key of ['left', 'top', 'width', 'height'] as const)
          if (patch[key] !== undefined) shape[key] = patch[key]!;
      }
      for (const { id, fill } of fills) {
        const bg = ctx.presentation.slides.getItem(id).background;
        bg.isMasterBackgroundFollowed = fill.kind === 'master';
        if (fill.kind === 'solid') bg.fill.setSolidFill({ color: fill.color, transparency: 0 });
        if (fill.kind === 'image')
          bg.fill.setPictureOrTextureFill({
            imageBase64: fill.imageBase64,
            transparency: fill.transparency / 100,
          });
      }
      if (proposal.slideOrder)
        reorderedIds(snapshot, proposal.slideOrder).forEach((id, index) =>
          ctx.presentation.slides.getItem(id).moveTo(index),
        );
      started = true;
      await ctx.sync();
    });
    const now = await readPresentation('all', reviewed);
    if (
      JSON.stringify(now.slideIds) !== JSON.stringify(reorderedIds(snapshot, proposal.slideOrder))
    )
      throw new Error('页面顺序核对未通过。');
    for (const { id, fill } of fills) {
      const actual = now.slides.find((s) => s.id === id)?.background;
      if (
        actual?.kind !== fill.kind ||
        (fill.kind === 'solid' && actual.kind === 'solid' && actual.color !== fill.color) ||
        (fill.kind === 'image' &&
          actual.kind === 'image' &&
          actual.transparency !== fill.transparency)
      )
        throw Error(
          t('背景回读与预览不一致。', 'The background read back differs from the preview.'),
        );
    }
    for (const patch of proposal.changes) {
      const shape = now.slides
        .find((s) => s.id === patch.slideId)
        ?.shapes.find((s) => s.id === patch.shapeId);
      if (!shape) throw new Error('修改后的对象未找到。');
      for (const key of Object.keys(patch).filter((k) => !['slideId', 'shapeId'].includes(k))) {
        // An empty frame reports hasText=false, so the read omits its text field.
        const actual =
            key === 'text' && textTypes.has(shape.type)
              ? (shape.text ?? '')
              : originalValue(shape, key),
          expected = (patch as unknown as Record<string, unknown>)[key];
        if (
          typeof expected === 'number' && typeof actual === 'number'
            ? Math.abs(expected - actual) > 0.15
            : actual !== expected
        )
          throw new Error(
            t(
              `部分改动的回读结果与方案不一致（${shape.name} · ${PATCH_LABELS[key] || key}）。`,
              `The value read back differs from the proposed change (${shape.name} · ${PATCH_LABELS[key] || key}).`,
            ),
          );
      }
    }
    return snapshot.scope === 'selected' ? refreshSelection(now) : now;
  } catch (error) {
    if (started)
      throw new Error(
        t(
          `Office 可能已应用部分改动，尚未确认全部成功。请检查页面，使用 Office 撤销或打开原稿备份；重新读取后再操作。${error instanceof Error && error.name !== 'RichApi.Error' ? ` ${error.message}` : ''}`,
          `Some changes may have been applied. Check the slides, use Undo or restore a backup, and read the presentation again before retrying.${error instanceof Error && error.name !== 'RichApi.Error' ? ` ${uiMessage(error.message)}` : ''}`,
        ),
      );
    throw error;
  }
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
          const pos = anchor === undefined ? before.length : before.indexOf(anchor) + 1;
          if (anchor !== undefined && !pos)
            throw Error(t('插入位置已变化。', 'The insertion point changed.'));
          ctx.presentation.insertSlidesFromBase64(base64, {
            formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
            ...(before.length ? { targetSlideId: before[pos - 1] } : {}),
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
