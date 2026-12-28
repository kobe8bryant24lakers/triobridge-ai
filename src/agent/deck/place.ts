import type {
  NewText,
  PresentationSnapshot,
  ShapeState,
  SlideState,
} from '../../presentation/types';
import { textUnits } from '../../presentation/text-width';
import { overlap, solid, textHeight } from './review';

// Where a new text goes. The model names the object it belongs under, or an edge of the slide;
// how large it is and what is in its way is worked out here.

export interface Spot {
  /** The ID of the object it goes below. Without one, or where there is no room, the last text. */
  under?: string;
  /** An edge or a corner: “bottom right”. It counts before `under`: models give both. */
  place?: string;
  font?: string;
  size?: number;
  color?: string;
  bold?: boolean;
  align?: 'Left' | 'Center' | 'Right';
  width?: number;
}
const INK = '#333333';
const GAP = 8;
/** The size of a note at an edge, and of a text that has none to look like. */
const NOTE = 12;
const USUAL = 18;
/** No text is smaller. */
const SMALLEST = 10;
/** PowerPoint's own margins inside a text box. */
const INSIDE = 14.4;
/** The edge or corner of a slide that words name. */
export function edgeIn(words: string): string | undefined {
  // 加上页码 says nothing of the top.
  const text = words.replace(/[加写放标带添印]上/g, '');
  const top = /[上顶]|\b(?:top|upper|header)\b/i.test(text);
  const bottom = /[下底]|页脚|\b(?:bottom|lower|footer)\b/i.test(text);
  if (top === bottom) return undefined;
  const side = /右|\bright\b/i.test(text)
    ? ' right'
    : /左|\bleft\b/i.test(text)
      ? ' left'
      : /中|\b(?:cent(?:er|re)|middle)\b/i.test(text)
        ? ''
        : ' right';
  return `${top ? 'top' : 'bottom'}${side}`;
}
const EDGES = ['top left', 'top', 'top right', 'bottom left', 'bottom', 'bottom right'];

const right = ({ left, width }: ShapeState) => left + width;
const bottom = ({ top, height }: ShapeState) => top + height;

/** How far the first text of a slide is from the side, within reason. */
export const marginOf = ({ shapes }: SlideState) => {
  const first = shapes.find((shape) => shape.text?.trim() && shape.role !== 'footer');
  return Math.min(72, Math.max(24, first?.left ?? 40));
};

export function placeText(
  slide: SlideState,
  given: string,
  { under, place, font, size: asked, color, bold, align, width: wide }: Spot,
  {
    size,
    slides,
    all = false,
    margin: usual,
  }: {
    size: NonNullable<PresentationSnapshot['size']>;
    slides: number;
    /** It has the same place on many slides, whatever is there on some of them. */
    all?: boolean;
    /** How far it is from the side, where the slide doesn't say. */
    margin?: number;
  },
): Omit<NewText, 'name'> {
  const text = given
    .replace(/\{page\}/g, String(slide.index + 1))
    .replace(/\{pages\}/g, String(slides));
  const texts = slide.shapes.filter((shape) => shape.text?.trim() && shape.role !== 'footer');
  const height = (fontSize: number, width: number) =>
    Math.ceil(
      textHeight({
        text,
        width,
        font: { name: null, size: fontSize, color: null, bold: null },
      } as ShapeState),
    );
  const look = {
    ...(bold !== undefined && { bold }),
    ...(font && { fontName: font }),
    text,
  };

  /** A text at an edge, as small as it has to be, and what is in its way all the same. */
  function edge(where: string, wanted: number): [Omit<NewText, 'name'>, ShapeState | undefined] {
    const margin = usual ?? marginOf(slide);
    const side = /right/i.test(where) ? 'Right' : /left/i.test(where) ? 'Left' : 'Center';
    let found: [Omit<NewText, 'name'>, ShapeState | undefined] | undefined;
    for (let fontSize = wanted; fontSize >= Math.min(wanted, SMALLEST); fontSize--) {
      const longest = Math.max(...text.split('\n').map(textUnits)) * fontSize * 1.05 + INSIDE;
      const width = Math.ceil(wide ?? Math.min(size.width - 2 * margin, Math.max(40, longest)));
      const high = height(fontSize, width);
      const left =
        side === 'Right'
          ? size.width - margin - width
          : side === 'Left'
            ? margin
            : (size.width - width) / 2;
      const box = {
        ...look,
        left,
        top: 0,
        width,
        height: high,
        fontSize,
        fontColor: color ?? INK,
        alignment: align ?? side,
      };
      const font = { name: null, size: fontSize, color: null, bold: null };
      const inWay = (top: number) =>
        slide.shapes.find(
          (one) =>
            solid(one) &&
            overlap({ ...box, top, font, id: '', name: '', type: 'TextBox' }, one) > 0.05,
        );
      // At the top it goes as low as it can, and at the bottom as high as a footer there says.
      const tops = /top/i.test(where)
        ? [GAP, GAP / 2, 0]
        : /bottom/i.test(where)
          ? [
              size.height - 12 - high,
              ...slide.shapes
                .filter((one) => one.text?.trim() && one.top > size.height * 0.85)
                .map((one) => one.top - high - 2),
            ]
          : [(size.height - high) / 2];
      const free = tops.find((top) => !inWay(top));
      if (free !== undefined) return [{ ...box, top: free }, undefined];
      found ??= [{ ...box, top: tops[0] }, inWay(tops[0])];
    }
    return found!;
  }

  if (place) {
    const at = (where: string) => edge(where, asked ?? NOTE);
    const [box, taken] = at(place);
    if (!taken || all) return box;
    const free = EDGES.filter((where) => !at(where)[1]);
    throw new Error(
      `the ${place} of slide ${slide.index + 1} is taken by #${taken.id}; free are ${free.join(', ') || 'none'}`,
    );
  }

  const below = [...texts].sort((a, b) => bottom(a) - bottom(b));
  const last = below[below.length - 1];
  const named = under && slide.shapes.find(({ id }) => id === under.replace(/^#/, ''));
  for (const over of new Set([named || last, last])) {
    const like = over && over.role !== 'title' ? over : undefined;
    const left = over?.left ?? 40;
    const width = Math.min(wide ?? over?.width ?? size.width - 80, size.width - left - 24);
    const top = over ? bottom(over) + GAP : 40;
    const limit = Math.min(
      size.height - 24,
      ...slide.shapes
        .filter(
          (one) =>
            one !== over && one.top >= top - GAP && one.left < left + width && right(one) > left,
        )
        .map((one) => one.top - 4),
    );
    let fontSize = asked ?? like?.font?.size ?? USUAL;
    while (fontSize > SMALLEST && top + height(fontSize, width) > limit) fontSize--;
    if (top + height(fontSize, width) > limit) continue;
    return {
      ...(like?.font?.name && { fontName: like.font.name }),
      ...look,
      left,
      top,
      width,
      height: height(fontSize, width),
      fontSize,
      fontColor: color ?? like?.font?.color ?? INK,
      alignment: align ?? 'Left',
    };
  }
  throw new Error(
    `there is no room below ${named || last ? `#${(named || last).id}` : 'the top'} on slide ${slide.index + 1}; give it a place at an edge, or make the slide again`,
  );
}
