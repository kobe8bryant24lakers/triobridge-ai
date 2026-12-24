import { slideScope, slidesToRedesign } from '../../../core/intent';
import { t } from '../../../i18n';
import { NO_SELECTION, NO_TEXT_SELECTION } from '../../../office/bridge';
import { tableFromText } from '../../../presentation/charts';
import { allTables } from '../../../presentation/content';
import { DEFAULT_THEME } from '../../../presentation/design-themes';
import { REDESIGN_LIMITS, redesignOf, type Redesign } from '../../../presentation/redesign';
import { joiningLook } from '../../../presentation/slide-look';
import type {
  MaterialContext,
  PresentationAccess,
  PresentationSnapshot,
  PresentationTheme,
  SlideDetails,
} from '../../../presentation/types';
import { englishCount } from '../../presentation-runtime';
import { pastedSource } from './actions';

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

/** What a change of the selected objects read, for its message: 选中的 3 个对象 · 第 4 页. */
export function objectsLabel({ slides: [slide] }: PresentationSnapshot, objects: string[]): string {
  const { length } = objects;
  return t(
    `选中的 ${length} 个对象 · 第 ${slide.index + 1} 页`,
    `${englishCount(length, 'selected object')} · slide ${slide.index + 1}`,
  );
}

/** A slide the words name that isn't there; the interface language translates it. */
export const NO_SUCH_SLIDE = '演示稿里没有这一页。请选中要重做的页后再发送。';

/**
 * Reads the slides to make again: the ones the words name (重做第 4 页), else the selected ones.
 * What the read leaves out, their tables and the theme's colours, comes from PowerPoint where it
 * can say; the slides are made again without it where it can't.
 */
export async function readRedesign(
  access: PresentationAccess | undefined,
  words: string,
  base: PresentationTheme,
): Promise<{ redesign: Redesign; label: () => string }> {
  if (!access?.capabilities.read) throw new Error(CANNOT_READ_SLIDES);
  const named = slidesToRedesign(words);
  const read = await access.read(named.length ? 'all' : 'selected');
  const slides = named.length
    ? read.slides.filter(({ index }) => named.includes(index + 1))
    : read.slides;
  if (slides.length < named.length) throw new Error(NO_SUCH_SLIDE);
  if (!slides.length) throw new Error(NO_SLIDES);
  const chosen = named.length ? { ...read, slides } : read;
  const details =
    slides.length > REDESIGN_LIMITS.slides
      ? undefined
      : await access
          .details?.(
            read,
            slides.map(({ id }) => id),
          )
          .catch(() => undefined);
  const objects = slides.reduce((total, slide) => total + slide.shapes.length, 0);
  return {
    redesign: { ...redesignOf(chosen, words, base, details), read },
    label: () =>
      named.length
        ? t(
            `第 ${named.join('、')} 页 · ${objects} 个对象`,
            `${named.length === 1 ? 'Slide' : 'Slides'} ${named.join(', ')} · ${englishCount(objects, 'object')}`,
          )
        : slidesLabel(read),
  };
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
export const NO_CHART_DATA =
  '图表需要数字：写在要求里，例如“Q1 10、Q2 12、Q3 15”；或选中有数字的页；也可以用 + 添加文字或文件。';

/** Plain text that a chart's figures are taken from. */
export interface TextSource {
  /** Its texts, as sources; empty when the figures are in the request itself. */
  context: MaterialContext;
  /** What the card calls it: 你的要求, 选中的第 4 页, 纪要.docx. */
  name: () => string;
  /** It can be named on the slide as a source: a file the audience could ask for. */
  citable: boolean;
  /** The selected slide it was read from, which the chart goes in after. */
  slide?: { id: string; index: number };
  /** The look of the slides it was read from, which the chart takes. */
  look?: PresentationTheme;
}

/** What a chart card starts from: pasted data, a file table's id, or plain text. */
export interface ChartSource {
  /** `'paste'`, or the id of a table in the reference files. */
  source: string;
  pasted: string;
  text?: TextSource;
  /** What was read, for the message: 粘贴的数据 · 2 行, or a table's or a slide's name; read when
      shown, so it follows the language. Nothing for figures in the request itself. */
  label?: () => string;
}

/** The table a chart is made from: a pasted one first, then the first in the reference files. */
export function chartSource(pasted: string, files: MaterialContext): ChartSource | undefined {
  if (pasted.trim()) {
    try {
      const rows = tableFromText(pasted).rows.length;
      return {
        source: 'paste',
        pasted,
        label: () => t(`粘贴的数据 · ${rows} 行`, `Pasted data · ${englishCount(rows, 'row')}`),
      };
    } catch {
      // Not a table: its figures are taken from it as text.
    }
  }
  const table = allTables(files)[0];
  return table && { source: table.id, pasted: '', label: () => table.name };
}

/**
 * The request, with any pasted text and the files' text, as what a chart's figures are taken
 * from: when `holds` finds figures in them.
 */
export function writtenSource(
  words: string,
  pasted: string,
  files: MaterialContext,
  holds: (text: string) => boolean,
): ChartSource | undefined {
  const paste = pasted.trim() ? pastedSource(pasted) : undefined;
  const documents = files.materials.filter((material) => material.text.trim());
  const materials = [...(paste ? [paste] : []), ...documents];
  if (!holds([words, ...materials.map((material) => material.text)].join('\n'))) return undefined;
  const names = () =>
    [
      ...(paste ? [t('粘贴的文字', 'the pasted text')] : []),
      ...documents.map((material) => material.name),
    ].join(t('、', ', '));
  return {
    source: 'paste',
    pasted: '',
    text: {
      context: { materials, includeImages: false },
      name: () => names() || t('你的要求', 'your request'),
      citable: documents.length > 0 && !paste,
    },
    label: materials.length
      ? () =>
          [
            ...(paste ? [t('粘贴的文字', 'Pasted text')] : []),
            ...documents.map((m) => m.name),
          ].join(' · ')
      : undefined,
  };
}

/** Reads the slides a chart's figures are taken from, and the theme's colours for its look. */
export async function readSlideSource(
  access: PresentationAccess | undefined,
  words: string,
): Promise<ChartSource | undefined> {
  const snapshot = await readSlides(access, words);
  const { id } = snapshot.slides[snapshot.slides.length - 1];
  return slideSource(snapshot, await access?.details?.(snapshot, [id]).catch(() => undefined));
}

/** The slides just read as what a chart's figures are taken from, if they have any text. */
export function slideSource(
  snapshot: PresentationSnapshot,
  details?: SlideDetails,
): ChartSource | undefined {
  const { slides, scope, size } = snapshot;
  if (!slides.some((slide) => slide.shapes.some((shape) => shape.text?.trim()))) return undefined;
  const last = slides[slides.length - 1];
  const name = (start: boolean) =>
    scope === 'all'
      ? t('整份演示稿', start ? 'Whole deck' : 'the whole deck')
      : slides.length > 1
        ? t(`选中的 ${slides.length} 页`, englishCount(slides.length, 'selected slide'))
        : t(
            `选中的第 ${last.index + 1} 页`,
            `${start ? 'Selected' : 'selected'} slide ${last.index + 1}`,
          );
  return {
    source: 'paste',
    pasted: '',
    text: {
      context: {
        materials: [
          {
            id: 'slides',
            name: name(true),
            kind: 'presentation',
            text: slidesText(snapshot),
            tables: [],
          },
        ],
        includeImages: false,
      },
      name: () => name(false),
      citable: false,
      slide: scope === 'selected' ? { id: last.id, index: last.index } : undefined,
      look: joiningLook(slides, DEFAULT_THEME, details?.colors, size),
    },
    label: () => name(true),
  };
}
