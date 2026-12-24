import { contrast, DEFAULT_THEME, readableOn } from './design-themes';
import type { PageSize, PresentationTheme, ShapeState, SlideState, ThemeColors } from './types';

// What new slides need to look like the ones they join: the fonts and colours the words of
// those slides use, their background, and their footer's words. Nothing is read here.

/** A colour as this app writes them, or nothing for one it can't use. */
const hex = (value?: string | null) =>
  value && /^#[0-9A-F]{6}$/i.test(value) ? value.toUpperCase() : undefined;
const PAGE = '#FFFFFF';
const NIGHT = '#17212E';
/** The look new decks started in up to v0.18.0. */
const FORMER = { accent: '#28604A', secondary: '#6F94A8', ink: '#25362D', palette: undefined };

/** A last line PowerPoint names itself, by the name each version gives it. */
const FOOTER_NAME = /footer|slide number|date placeholder|页脚|编号占位符|日期占位符/i;
const NUMBER_OR_DATE =
  /^(?:第?\s*\d+\s*页?|\d+\s*[/／|]\s*\d+|\d{1,4}\s*[-/.年]\s*\d{1,2}(?:\s*[-/.月]\s*(?:\d{1,4}\s*日?)?)?)$/;
const REMINDER = /^(?:请核对内容与数据|Verify the content and data)$/;

/** Whether a shape is the slide's last line: by its role, its name, or its place and small type. */
export function isSlideFooter(shape: ShapeState, size: PageSize | null): boolean {
  return (
    shape.role === 'footer' ||
    FOOTER_NAME.test(shape.name) ||
    (shape.top >= (size?.height ?? 540) * 0.88 && (shape.font?.size ?? 99) <= 14)
  );
}

/** A footer's own words, such as a source. A page number, a date or a reminder isn't one. */
export function slideFooter(slide: SlideState, size: PageSize | null): string | undefined {
  const words = slide.shapes
    .filter((shape) => shape.text?.trim() && isSlideFooter(shape, size))
    .sort((a, b) => a.left - b.left)
    .map((shape) => shape.text!.replace(/\s+/g, ' ').trim())
    .filter((text) => !NUMBER_OR_DATE.test(text) && !REMINDER.test(text));
  return words.length ? words.join(' · ').slice(0, 300) : undefined;
}

/** The value with the most weight behind it. */
function most<T>(entries: [T | undefined, number][]): T | undefined {
  const weights = new Map<T, number>();
  for (const [value, weight] of entries)
    if (value !== undefined) weights.set(value, (weights.get(value) ?? 0) + weight);
  return [...weights].sort((a, b) => b[1] - a[1])[0]?.[0];
}
/** A font by name; a reference to the theme's, such as +mn-lt, names none. */
const fontOf = ({ font }: ShapeState) => {
  const name = font?.name?.trim();
  return name && !name.startsWith('+') && name.length <= 80 ? name : undefined;
};
const colourOf = ({ font }: ShapeState) => hex(font?.color);
/** Neither grey nor nearly so: a colour someone chose. */
const colourful = (value: string) => {
  const channels = [1, 3, 5].map((i) => parseInt(value.slice(i, i + 2), 16));
  return Math.max(...channels) - Math.min(...channels) >= 40;
};

const WIDTH = 960;
/** The style of a slide TrioBridge made, by the mark under its title. */
function styleOf(slides: SlideState[], size: PageSize | null): PresentationTheme['style'] {
  const width = size?.width ?? WIDTH;
  const marks = slides.flatMap(({ shapes }) => shapes.filter(({ text }) => !text?.trim()));
  const about = (value: number, share: number) => Math.abs(value / width - share) < 0.01;
  if (marks.some((shape) => shape.height < 2 && about(shape.width, 0.89))) return 'classic';
  if (marks.some((shape) => shape.height < 12 && about(shape.width, 0.07))) return 'bold';
}

/**
 * A theme that looks like these slides. `colors` are the presentation's own where PowerPoint
 * tells them, and `base` is what's left to go by.
 */
export function slideLook(
  slides: SlideState[],
  base: PresentationTheme,
  colors?: ThemeColors,
  size: PageSize | null = null,
): PresentationTheme {
  const texts = slides.flatMap((slide) =>
    slide.shapes
      .filter((shape) => shape.text?.trim() && !isSlideFooter(shape, size))
      .map((shape) => ({
        shape,
        length: shape.text!.trim().length,
        title: shape.role === 'title' || shape.text!.trim() === slide.title.trim(),
      })),
  );
  const titles = texts.filter(({ title }) => title),
    body = texts.filter(({ title }) => !title);
  const by = <T>(from: typeof texts, value: (shape: ShapeState) => T | undefined) =>
    most(from.map(({ shape, length }): [T | undefined, number] => [value(shape), length]));

  const headingFont = by(titles, fontOf);
  const font = by(body, fontOf) ?? headingFont ?? base.font;
  const titleInk = by(titles, colourOf);
  const ink = by(body, colourOf) ?? titleInk;

  const own = slides.map(({ background }) => background).find((fill) => fill?.kind !== 'master');
  const fill = own?.kind === 'gradient' ? own : undefined;
  const background =
    (own?.kind === 'solid' && hex(own.color)) || fill?.from || pageFor(ink, colors);

  const made = slides.some(({ shapes }) =>
    shapes.some(({ name }) => /^TrioBridge (?:Title|Content|Footer)$/.test(name)),
  );
  // A colour used for emphasis: a big figure counts for more than a word in a sentence.
  const emphasis = most(
    body.map(({ shape, length }): [string | undefined, number] => {
      const colour = colourOf(shape);
      return [colour && colourful(colour) ? colour : undefined, Math.min(length, 20)];
    }),
  );
  // A slide of words from a deck nobody styled only says which look it has by its ink.
  const deck = (made && [base, DEFAULT_THEME, FORMER].find((look) => look.ink === ink)) || base;
  // The file of a slide made here keeps Office's own theme, so its colours say nothing.
  const [first, second, ...rest] = made ? [] : (colors?.accents ?? []).map(hex);
  const accent =
    [titleInk, first, emphasis].find(
      (colour) => colour && colourful(colour) && contrast(background, colour) >= 1.5,
    ) ?? deck.accent;
  const secondary = made ? deck.secondary : second;
  const palette = made
    ? (deck.palette ?? [])
    : rest.filter((colour): colour is string => Boolean(colour));
  return {
    font,
    headingFont: headingFont ?? font,
    accent: accent.toUpperCase(),
    ...(secondary && { secondary }),
    ...(palette.length && { palette }),
    ink: readableOn(background, ink ?? base.ink),
    background,
    ...(titleInk && { titleInk }),
    ...(fill && { fill }),
    style: made ? (styleOf(slides, size) ?? base.style ?? 'classic') : 'minimal',
  };
}

/** That look for slides that go in beside these: one slide's footer too, and no page number. */
export function joiningLook(
  slides: SlideState[],
  base: PresentationTheme,
  colors?: ThemeColors,
  size: PageSize | null = null,
): PresentationTheme {
  return {
    ...slideLook(slides, base, colors, size),
    footer: (slides.length === 1 && slideFooter(slides[0], size)) || '',
  };
}

/** The page a master gives, by the words on it: light words need a dark one. */
function pageFor(ink: string | undefined, colors?: ThemeColors): string {
  const light = hex(colors?.light) ?? PAGE,
    dark = hex(colors?.dark) ?? NIGHT;
  if (!ink) return light;
  return contrast(light, ink) >= contrast(dark, ink) ? light : dark;
}
