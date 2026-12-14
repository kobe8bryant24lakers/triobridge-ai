import { slideScope } from '../../../core/intent';
import { t } from '../../../i18n';
import { NO_SELECTION, NO_TEXT_SELECTION } from '../../../office/bridge';
import type { PresentationAccess, PresentationSnapshot } from '../../../presentation/types';
import { englishCount } from '../../presentation-runtime';

/** The slide read's own errors, worded as Office's so the interface language translates them. */
const CANNOT_READ_SLIDES =
  '当前 PowerPoint 版本无法读取页面对象，请更新 Office。仍可根据素材生成并下载 PPT。';
const NO_SLIDES = '请在左侧缩略图中选中至少一页。';

/**
 * Reads what a slide change works on: the selected slides, or the whole deck when the words
 * ask for it. A read with no slides fails, as Office's does when none are selected.
 */
export async function readSlides(
  access: PresentationAccess | undefined,
  words: string,
): Promise<PresentationSnapshot> {
  if (!access?.capabilities.read) throw new Error(CANNOT_READ_SLIDES);
  const snapshot = await access.read(slideScope(words));
  if (!snapshot.slides.length) throw new Error(NO_SLIDES);
  return snapshot;
}

/** What a slide change read, for its message: 选中的 2 页 · 14 个对象, or 整份 12 页 · 60 个对象. */
export function slidesLabel(snapshot: PresentationSnapshot): string {
  const slides = snapshot.slides.length;
  const objects = snapshot.slides.reduce((total, slide) => total + slide.shapes.length, 0);
  return snapshot.scope === 'all'
    ? t(
        `整份 ${slides} 页 · ${objects} 个对象`,
        `Whole deck, ${englishCount(slides, 'slide')} · ${englishCount(objects, 'object')}`,
      )
    : t(
        `选中的 ${slides} 页 · ${objects} 个对象`,
        `${englishCount(slides, 'selected slide')} · ${englishCount(objects, 'object')}`,
      );
}

/** A text read that found no text selected: nothing at all, or slides instead of text. */
export function isTextReadError(error: unknown): boolean {
  return (
    error instanceof Error &&
    (error.message === NO_SELECTION || error.message === NO_TEXT_SELECTION)
  );
}
