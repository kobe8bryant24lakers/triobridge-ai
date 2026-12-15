import { slideScope } from '../../../core/intent';
import { t } from '../../../i18n';
import { NO_SELECTION, NO_TEXT_SELECTION } from '../../../office/bridge';
import { tableFromText } from '../../../presentation/charts';
import { allTables } from '../../../presentation/content';
import type {
  MaterialContext,
  PresentationAccess,
  PresentationSnapshot,
} from '../../../presentation/types';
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

/**
 * The text a question about slides sends: each slide's number and title, then its shapes'
 * text without the title's repeat. Slides are separated by a blank line.
 */
export function slidesText(snapshot: PresentationSnapshot): string {
  return snapshot.slides
    .map((slide) => {
      const title = slide.title.trim();
      const number = t(`第 ${slide.index + 1} 页`, `Slide ${slide.index + 1}`);
      const heading = title ? `${number}${t('：', ': ')}${title}` : number;
      const texts = slide.shapes
        .map((shape) => shape.text?.trim() ?? '')
        .filter((text) => text && text !== title);
      return [heading, ...texts].join('\n');
    })
    .join('\n\n');
}

/** A text read that found no text selected: nothing at all, or slides instead of text. */
export function isTextReadError(error: unknown): boolean {
  return (
    error instanceof Error &&
    (error.message === NO_SELECTION || error.message === NO_TEXT_SELECTION)
  );
}

/** A chart request with nothing to chart; the interface language translates it. */
export const NO_CHART_DATA = '图表需要数据：用 + 粘贴文字 或 参考文件… 添加表格。';

/** What a chart card starts from: pasted data, or a file table's id, and its chip. */
export interface ChartSource {
  /** `'paste'`, or the id of a table in the reference files. */
  source: string;
  pasted: string;
  /** 粘贴的数据 · 2 行, or the table's name; read when shown, so it follows the language. */
  label: () => string;
}

/**
 * The data a chart is made from: pasted text that is a table first, then the first table in
 * the reference files. Undefined when there is neither; pasted text that isn't a table, with
 * no file table to fall back on, throws why.
 */
export function chartSource(pasted: string, files: MaterialContext): ChartSource | undefined {
  let notATable: unknown;
  if (pasted.trim()) {
    try {
      const rows = tableFromText(pasted).rows.length;
      return {
        source: 'paste',
        pasted,
        label: () => t(`粘贴的数据 · ${rows} 行`, `Pasted data · ${englishCount(rows, 'row')}`),
      };
    } catch (error) {
      notATable = error;
    }
  }
  const table = allTables(files)[0];
  if (table) return { source: table.id, pasted: '', label: () => table.name };
  if (notATable) throw notATable;
  return undefined;
}
