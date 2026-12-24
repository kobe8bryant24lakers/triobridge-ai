import { t } from '../i18n';
import { allTables } from './content';
import { chartData } from './charts';
import { contrast, readableOn } from './design-themes';
import { onePoint, textUnits } from './text-width';
import type {
  ChartData,
  ChartKind,
  DeckSlide,
  MaterialContext,
  MaterialTable,
  PageSize,
  PresentationTheme,
} from './types';

/** Geometry in inches, exactly as handed to pptxgenjs. */
export interface SceneBox {
  x: number;
  y: number;
  w: number;
  h: number;
}
export type SceneElement =
  | {
      kind: 'text';
      text: string;
      box: SceneBox;
      fontSize: number;
      fontFace: string;
      /** RRGGBB without '#', as pptxgenjs expects. */
      color: string;
      bold?: boolean;
      align?: 'left' | 'center' | 'right';
      valign: 'top' | 'middle';
      wrap?: false;
      name: 'TrioBridge Title' | 'TrioBridge Content' | 'TrioBridge Footer';
      /**
       * A bullet list: one paragraph per item, and `text` is the items joined by newlines.
       * `indent` and `space` (after each item but the last) are in points; `color` is RRGGBB.
       */
      list?: { items: string[]; indent: number; space: number; color: string };
    }
  | { kind: 'rect' | 'ellipse'; box: SceneBox; fill: string }
  | { kind: 'line'; box: SceneBox; color: string; width: number }
  | { kind: 'image'; box: SceneBox; data: string; alt: string }
  | { kind: 'chart'; box: SceneBox; data: ChartData; type: ChartKind; unit?: string }
  | {
      kind: 'table';
      box: SceneBox;
      headers: string[];
      rows: string[][];
      fontSize: number;
      colW: number[];
      rowH: number[];
      font: string;
      ink: string;
      headerFill: string;
      headerInk: string;
      bodyFill: string;
      line: string;
    }
  /** Preview only: stands in for content the export would refuse. Never exported. */
  | { kind: 'placeholder'; box: SceneBox; text: string };
export interface SlideScene {
  elements: SceneElement[];
  notes: string;
  /** Reasons the export would refuse this slide; the preview still draws it. */
  problems: string[];
}

export const color = (s: string) => s.replace(/^#/, '');
/** True for text with CJK ideographs, kana, hangul or full-width forms. */
export const hasCjk = (text: string) =>
  /[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF]/.test(text);
export { textUnits };

const TOKENS = /[^\x00-\x7F]|[\x21-\x7E]+[\t ]*|[\t ]+/g;
/**
 * Estimates how many lines `value` takes at `size` points in a box `widthPt` wide, wrapping as a
 * text box does: CJK characters break anywhere, Latin words move to the next line whole, and a
 * word longer than a line breaks inside. Widths come from `textUnits`, with spaces at 0.28 em.
 */
export function lineCount(value: string, size: number, widthPt: number) {
  const room = widthPt / size;
  let lines = 0;
  for (const paragraph of value.split('\n')) {
    lines++;
    let used = 0;
    for (const token of paragraph.match(TOKENS) ?? []) {
      // A space is about half as wide as a letter.
      const visible = textUnits(token.trimEnd()),
        full = visible + 0.28 * (token.length - token.trimEnd().length);
      if (used > 0 && used + visible > room) {
        lines++;
        used = 0;
      }
      if (visible > room) {
        const whole = Math.ceil(visible / room) - 1;
        lines += whole;
        used = visible - whole * room + (full - visible);
      } else used += full;
    }
  }
  return lines;
}

/**
 * The largest list size from `max` down to `min` design points whose estimated height fits 90% of
 * the box. Lines are estimated per item against the width left of the bullet indent; items are
 * spaced by half the font size. Returns `min` when nothing fits, leaving the rest to shrink-to-fit.
 */
export function fitList(
  values: string[],
  widthPt: number,
  heightPt: number,
  min: number,
  max: number,
  scale = 1,
) {
  for (let design = max; design > min; design--)
    if (listHeight(values, widthPt, design * scale) <= 0.9 * heightPt) return design;
  return min;
}

/**
 * Estimated height in points of a bullet list at `fontSize` points in a box `widthPt` wide: its
 * lines at 1.2 line spacing, the bullet indent taken from the width, and half the font size
 * between items.
 */
export function listHeight(values: string[], widthPt: number, fontSize: number) {
  return (
    values.reduce(
      (sum, value) => sum + lineCount(value, fontSize, widthPt - 0.9 * fontSize) * fontSize * 1.2,
      0,
    ) +
    Math.max(0, values.length - 1) * 0.5 * fontSize
  );
}

/**
 * Sizes a content-slide title: 30 pt when it fits one line, otherwise the largest size from 30
 * down to 24 pt that fits two lines. `overflow` marks a title that needs more than two lines even
 * at 24 pt; it keeps a two-line box and relies on shrink-to-fit. Sizes are design points, before
 * the page scale, and lines are estimated against 90% of the width.
 *
 * `width` (points) is the box width. A mostly-CJK two-line title gets the narrowest width that
 * still holds it in two lines, so both lines come out about equally long instead of leaving a
 * character or two on the second line. CJK glyphs are one em wide in every font, but Latin widths
 * vary by a quarter or more between fonts, so titles with more Latin text keep the full width.
 */
export function titleFit(
  title: string,
  widthPt: number,
  scale = 1,
): { fontSize: number; lines: 1 | 2; overflow: boolean; width: number } {
  const lines = (size: number, width = widthPt) => lineCount(title, size * scale, 0.9 * width);
  if (lines(30) === 1) return { fontSize: 30, lines: 1, overflow: false, width: widthPt };
  for (let size = 30; size >= 24; size--)
    if (lines(size) <= 2) {
      const latin = textUnits([...title].filter((c) => c <= '\x7F').join(''));
      if (latin > 0.3 * textUnits(title))
        return { fontSize: size, lines: 2, overflow: false, width: widthPt };
      let [narrow, wide] = [widthPt / 2, widthPt];
      while (wide - narrow > 0.5) {
        const middle = (narrow + wide) / 2;
        if (lines(size, middle) <= 2) wide = middle;
        else narrow = middle;
      }
      return { fontSize: size, lines: 2, overflow: false, width: wide };
    }
  return { fontSize: 24, lines: 2, overflow: true, width: widthPt };
}

/** Mixes `amount` (0–1) of colour `a` into colour `b`. Takes #RRGGBB or RRGGBB; returns RRGGBB. */
export function tint(a: string, b: string, amount: number) {
  const rgb = (value: string) =>
    [0, 2, 4].map((i) => parseInt(value.replace(/^#/, '').slice(i, i + 2), 16));
  const [from, to] = [rgb(a), rgb(b)];
  return from
    .map((v, i) =>
      Math.round(v * amount + to[i] * (1 - amount))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();
}

/** The grid and axis of a chart, RRGGBB, and the lines of a table: the slide's own ink, quiet on a
    light or dark page. */
export function chartLines({ ink, background }: Pick<PresentationTheme, 'ink' | 'background'>) {
  const dark = contrast(background, '#FFFFFF') > contrast(background, '#111111');
  const [grid, axis] = dark ? [0.16, 0.32] : [0.11, 0.2];
  return { grid: tint(ink, background, grid), axis: tint(ink, background, axis) };
}

/** The bullets of a list: one per point, whatever lines it came in. Blank ones are dropped. */
const points = (values: string[]) => values.map(onePoint).filter((value) => value.trim());

type TextOptions = {
  /** Marks the slide title; otherwise text of 28 pt or more in the top half counts as one. */
  heading?: boolean;
  /**
   * Names the box the slide's title, which working-copy tools read; defaults to `heading`. A big
   * number set in the heading font is still content.
   */
  title?: boolean;
  color?: string;
  bold?: boolean;
  valign?: 'top' | 'middle';
  align?: 'left' | 'center' | 'right';
  wrap?: false;
};

/**
 * A section slide's 1-based number among the deck's section slides, counted in deck order, so
 * moving slides renumbers them; undefined for other slides.
 */
export function sectionNumber(slides: DeckSlide[], index: number): number | undefined {
  if (slides[index]?.layout !== 'section') return undefined;
  return slides.slice(0, index + 1).filter((slide) => slide.layout === 'section').length;
}

/**
 * Lays out one slide as an ordered list of elements (the order is the z-order). The export and
 * the workbench preview both draw from this, so the preview cannot drift from the PPTX. It never
 * throws: content the export would refuse is reported in `problems` and still drawn.
 */
export function layoutSlide(
  page: DeckSlide,
  index: number,
  total: number,
  context: MaterialContext,
  theme: PresentationTheme,
  size: PageSize,
  /** A section slide's number among the deck's section slides (see `sectionNumber`). */
  section?: number,
): SlideScene {
  const frame = theme.frame;
  if (!frame) return layoutOnPage(page, index, total, context, theme, size, undefined, section);
  const content = frame.content;
  if ((page.layout === 'cover' || page.layout === 'closing') && frame.cover)
    return layoutOnPage(page, index, total, context, theme, size, {
      ...frame.cover,
      footer: content.y + content.h - 0.045,
    });
  if (page.layout === 'section' && frame.section)
    return layoutOnPage(
      page,
      index,
      total,
      context,
      theme,
      size,
      { ...frame.section, footer: content.y + content.h - 0.045 },
      section,
    );
  // Inside a template, content slides are laid out on a page the size of the template's title
  // and body area, then moved onto it, clear of the template's own art.
  const scene = layoutOnPage(
    page,
    index,
    total,
    context,
    theme,
    { width: content.w * size.width, height: content.h * size.height },
    undefined,
    section,
  );
  const dx = (content.x * size.width) / 72,
    dy = (content.y * size.height) / 72;
  return {
    ...scene,
    elements: scene.elements.map((e) => ({
      ...e,
      box: { ...e.box, x: e.box.x + dx, y: e.box.y + dy },
    })),
  };
}

type Fraction = { x: number; y: number; w: number; h: number };
function layoutOnPage(
  page: DeckSlide,
  index: number,
  total: number,
  context: MaterialContext,
  theme: PresentationTheme,
  size: PageSize,
  /**
   * A template layout with its own placeholders (its title slide, or its Section Header for a
   * section slide): where the title and subtitle go, their colours, and the footer's top.
   */
  templateLayout?: {
    title: Fraction;
    subtitle?: Fraction;
    titleColor?: string;
    subtitleColor?: string;
    footer: number;
  },
  section?: number,
): SlideScene {
  const elements: SceneElement[] = [];
  const problems: string[] = [];
  const w = size.width / 72,
    h = size.height / 72,
    scale = Math.min(w / 13.333, h / 7.5);
  const accentText = readableOn(theme.background, theme.accent);
  const onAccent = readableOn(theme.accent, '#FFFFFF');
  const tables = allTables(context);
  /** A template's East Asian font for text with CJK, else the theme's Latin font. */
  const face = (value: string, heading: boolean) =>
    (hasCjk(value) && (heading ? theme.headingFontEa || theme.fontEa : theme.fontEa)) ||
    (heading ? theme.headingFont || theme.font : theme.font);
  const name = t(`第 ${index + 1} 页`, `Slide ${index + 1}`);
  // The template's layout colours its own text (e.g. white on a dark picture); the subtitle and
  // footers follow the subtitle's colour, else the title's.
  const coverInk = templateLayout && (templateLayout.subtitleColor ?? templateLayout.titleColor);
  const style = theme.style ?? 'classic';
  // Bold fills covers, closing and section slides with the accent, unless the slide has its own
  // background or sits in a company template, whose layouts draw these slides.
  const filled =
    style === 'bold' &&
    !theme.frame &&
    !page.background &&
    (page.layout === 'cover' || page.layout === 'closing' || page.layout === 'section');
  const footerInk = filled ? onAccent : coverInk;
  /** Card tints: metric cards, and comparison cards plain and recommended. */
  const tints = {
    classic: { card: 0.08, option: 0.07, chosen: 0.18 },
    bold: { card: 0.16, option: 0.12, chosen: 0.28 },
    minimal: { card: 0.04, option: 0.035, chosen: 0.12 },
  }[style];
  const tx = (
    value: string,
    x: number,
    y: number,
    width: number,
    height: number,
    fontSize = 22,
    options: TextOptions = {},
  ) => {
    const heading = options.heading ?? (fontSize >= 28 && y < 0.5);
    elements.push({
      kind: 'text',
      text: value,
      box: { x: x * w, y: y * h, w: width * w, h: height * h },
      fontSize: fontSize * scale,
      fontFace: face(value, heading),
      color:
        options.color ??
        color(
          heading && theme.titleInk
            ? readableOn(theme.background, theme.titleInk)
            : heading && theme.headingFont
              ? accentText
              : theme.ink,
        ),
      valign: options.valign ?? 'middle',
      name:
        y >= 0.88 || fontSize <= 12
          ? 'TrioBridge Footer'
          : (options.title ?? heading)
            ? 'TrioBridge Title'
            : 'TrioBridge Content',
      ...(options.bold && { bold: true }),
      ...(options.align && { align: options.align }),
      ...(options.wrap === false && { wrap: false as const }),
    });
  };
  const rect = (x: number, y: number, width: number, height: number, fill: string) =>
    elements.push({ kind: 'rect', box: { x: x * w, y: y * h, w: width * w, h: height * h }, fill });
  /** The design size that fits every list in its own box (paired lists share one size). */
  const listSize = (lists: [string[], number, number][], min: number, max: number) =>
    Math.min(
      ...lists.map(([values, width, height]) =>
        fitList(values, width * size.width, height * size.height, min, max, scale),
      ),
    );
  const list = (
    values: string[],
    x: number,
    y: number,
    width: number,
    height: number,
    design: number,
    valign: 'top' | 'middle',
  ) => {
    if (!values.length) return;
    const fontSize = design * scale;
    elements.push({
      kind: 'text',
      text: values.join('\n'),
      box: { x: x * w, y: y * h, w: width * w, h: height * h },
      fontSize,
      fontFace: face(values.join(''), false),
      color: color(theme.ink),
      valign,
      name: 'TrioBridge Content',
      list: {
        items: values,
        indent: Math.round(0.9 * fontSize),
        space: Math.round(0.5 * fontSize),
        color: color(theme.accent),
      },
    });
  };
  /**
   * Picks the largest pair of sizes (stepping down together to their minimums) whose layout fits
   * with line spacing plus a 20% margin (factor 1.44); failing that, with line spacing alone
   * (1.2), before anything is left to shrink-to-fit.
   */
  const fitSizes = (
    [a, b]: [number, number],
    [minA, minB]: [number, number],
    fits: (pair: [number, number], factor: number) => boolean,
  ) => {
    const pairs: [number, number][] = [];
    for (let k = 0; a - k > minA || b - k > minB; k++)
      pairs.push([Math.max(minA, a - k), Math.max(minB, b - k)]);
    pairs.push([minA, minB]);
    for (const factor of [1.44, 1.2])
      for (const pair of pairs) if (fits(pair, factor)) return { pair, factor };
    return { pair: pairs[pairs.length - 1], factor: 1.2 };
  };
  const problem = (text: string, box: SceneBox) => {
    problems.push(text);
    elements.push({ kind: 'placeholder', box, text });
  };
  /** Draws the slide's chart in `box` and returns its table, or says there why it can't. */
  const drawChart = (box: SceneBox): MaterialTable | undefined => {
    const c = page.chart;
    const table = c && tables.find((x) => x.id === c.tableId);
    if (!c || !table) {
      problem(t(`${name}的数据表已不可用。`, `${name}’s table is no longer available.`), box);
      return;
    }
    let data: ChartData;
    try {
      data = chartData(table, c.category, c.series, c.type);
    } catch (error) {
      problem(
        t(
          `${name}的图表数据无法绘制：${(error as Error).message}`,
          `${name}’s chart can’t be drawn: ${(error as Error).message}`,
        ),
        box,
      );
      return;
    }
    elements.push({ kind: 'chart', box, data, type: c.type, unit: c.unit });
    return table;
  };
  /**
   * Estimated height, as a fraction of the page, of `value` at `design` points in a box `width`
   * (a fraction of the page) wide, with lines estimated against 90% of the width.
   */
  const textHeight = (value: string, width: number, design: number) =>
    (lineCount(value, design * scale, 0.9 * width * size.width) * design * scale * 1.2) /
    size.height;
  /** The largest design size from `max` down to `min` whose text fills at most 90% of `height`. */
  const fitText = (value: string, width: number, height: number, max: number, min: number) => {
    let design = max;
    while (design > min && textHeight(value, width, design) > 0.9 * height) design--;
    return design;
  };
  /** A quieter ink for supporting lines, still readable on the background. */
  const mutedInk = color(
    readableOn(theme.background, '#' + tint(theme.ink, theme.background, 0.72)),
  );
  if (templateLayout) {
    // The template's layout draws its own art; text goes in its placeholders.
    const fit = (value: string, b: Fraction, max: number, min: number) =>
      fitText(value, b.w, b.h, max, min);
    const { title, titleColor } = templateLayout;
    const titleOptions: TextOptions = {
      bold: true,
      heading: true,
      ...(titleColor && { color: color(titleColor) }),
    };
    if (page.layout === 'section') {
      // The section's number sits before its name, on the name's line, at the same size.
      const label = section ? String(section).padStart(2, '0') : '';
      const labelW = label
        ? Math.min(title.w / 3, ((textUnits(label) + 0.8) * 40 * scale) / size.width)
        : 0;
      const nameSize = fit(page.title, { ...title, w: title.w - labelW }, 40, 28);
      if (label)
        tx(label, title.x, title.y, labelW, title.h, nameSize, {
          ...titleOptions,
          heading: false,
          wrap: false,
        });
      tx(page.title, title.x + labelW, title.y, title.w - labelW, title.h, nameSize, titleOptions);
    } else
      tx(
        page.title,
        title.x,
        title.y,
        title.w,
        title.h,
        fit(page.title, title, 40, 28),
        titleOptions,
      );
    const subtitle = templateLayout.subtitle ?? {
      x: title.x,
      y: title.y + title.h + 0.03,
      w: title.w,
      h: 0.15,
    };
    if (page.subtitle) {
      const subtitleSize = fit(page.subtitle, subtitle, 22, 16);
      // A section's text placeholder can reach the footer, so its box is only as tall as its text.
      const height =
        page.layout === 'section'
          ? Math.min(subtitle.h, textHeight(page.subtitle, subtitle.w, subtitleSize) / 0.9)
          : subtitle.h;
      tx(page.subtitle, subtitle.x, subtitle.y, subtitle.w, height, subtitleSize, {
        valign: 'top',
        ...(coverInk && { color: color(coverInk) }),
      });
    }
  } else if ((page.layout === 'cover' || page.layout === 'closing') && style === 'classic') {
    rect(0, 0, 0.36, 1, color(theme.accent));
    tx(page.title, 0.42, 0.24, 0.52, 0.25, 40, { bold: true });
    tx(page.subtitle || '', 0.42, 0.55, 0.5, 0.2, 22, { valign: 'top' });
  } else if (
    page.layout === 'statement' ||
    page.layout === 'section' ||
    page.layout === 'cover' ||
    page.layout === 'closing'
  ) {
    // One message, a section's name, or (in bold and minimal styles) a cover's title in large
    // type: under a short accent bar, or under the section's number. The subtitle sits beneath
    // in a quieter ink. The block is centered between the top margin and the footer. In bold,
    // covers and section slides are filled with the accent and their text is readable on it.
    const x = 0.1,
      width = 0.8,
      top = 0.1,
      bottom = 0.86;
    const sectionSlide = page.layout === 'section';
    if (filled) rect(0, 0, 1, 1, color(theme.accent));
    const ink = filled ? color(onAccent) : undefined;
    const label = sectionSlide && section ? String(section).padStart(2, '0') : '';
    const numberSize = style === 'minimal' ? 32 : 60;
    // A bar for statements and covers (a hairline in minimal), the number for sections.
    const lead = !sectionSlide
      ? style === 'minimal' && page.layout !== 'statement'
        ? 0.006
        : 0.012
      : label
        ? (numberSize * scale * 1.2) / size.height
        : 0;
    const leadGap = lead ? (sectionSlide ? 0.02 : 0.04) : 0;
    const titleRoom = sectionSlide ? 0.36 : 0.46;
    const titleSize = fitText(page.title, width, titleRoom, sectionSlide ? 40 : 44, 28);
    const titleBox = Math.min(titleRoom, textHeight(page.title, width, titleSize) / 0.9);
    const subtitle = page.subtitle?.trim() ? page.subtitle : '';
    const subtitleSize = subtitle ? fitText(subtitle, width, 0.2, 22, 16) : 0;
    const subtitleBox = subtitle
      ? Math.min(0.2, textHeight(subtitle, width, subtitleSize) / 0.9)
      : 0;
    const block = lead + leadGap + titleBox + (subtitle ? 0.03 + subtitleBox : 0);
    let y = top + Math.max(0, (bottom - top - block) / 2);
    if (!sectionSlide) rect(x, y, 0.07, lead, ink ?? color(theme.accent));
    else if (label)
      tx(label, x, y, 0.3, lead, numberSize, {
        bold: true,
        heading: false,
        color: ink ?? color(accentText),
        valign: 'top',
        wrap: false,
      });
    y += lead + leadGap;
    tx(page.title, x, y, width, titleBox, titleSize, {
      bold: true,
      heading: true,
      valign: 'top',
      ...(ink && { color: ink }),
    });
    if (subtitle)
      tx(subtitle, x, y + titleBox + 0.03, width, subtitleBox, subtitleSize, {
        valign: 'top',
        color: ink ?? mutedInk,
      });
  } else {
    // A takeaway that needs two lines gets a taller title box. The rule and the content move
    // down by `shift`, which is exactly 0 for a one-line title, and content bottoms stay put.
    const fit = titleFit(page.title, 0.89 * size.width, scale);
    const titleHeight = fit.lines === 1 ? 0.115 : (2.4 * fit.fontSize * scale) / 72 / h + 0.02;
    const shift = fit.lines === 1 ? 0 : 0.06 + titleHeight + 0.025 - 0.2;
    const titleWidth = fit.lines === 1 ? 0.89 : fit.width / size.width;
    tx(page.title, 0.055, 0.06, titleWidth, titleHeight, fit.fontSize, {
      bold: true,
      heading: true,
    });
    // The title's mark: a thin full-width rule (classic), a short thick bar (bold) or nothing.
    if (style === 'classic')
      elements.push({
        kind: 'line',
        box: { x: 0.055 * w, y: (0.2 + shift) * h, w: 0.89 * w, h: 0 },
        color: color(theme.accent),
        width: 1.2,
      });
    else if (style === 'bold') rect(0.055, 0.2 + shift - 0.006, 0.07, 0.012, color(theme.accent));
    switch (page.layout) {
      case 'bullets': {
        const items = points(page.bullets ?? []);
        if (page.arrangement === 'bulletsInColumns') {
          // Paired lists start at the top and share one size, so their rows line up.
          const halves = [
            items.slice(0, Math.ceil(items.length / 2)),
            items.slice(Math.ceil(items.length / 2)),
          ];
          const design = listSize(
            halves.map((half): [string[], number, number] => [half, 0.415, 0.56 - shift]),
            18,
            24,
          );
          // The pair is centered as a block on its taller list; both start on the same line.
          const tallest =
            Math.max(
              ...halves.map((half) => listHeight(half, 0.415 * size.width, design * scale)),
            ) / size.height;
          const y = 0.27 + shift + Math.max(0, (0.56 - shift - tallest) / 2);
          list(halves[0], 0.065, y, 0.415, 0.83 - y, design, 'top');
          list(halves[1], 0.525, y, 0.415, 0.83 - y, design, 'top');
        } else
          list(
            items,
            0.065,
            0.27 + shift,
            0.86,
            0.56 - shift,
            listSize([[items, 0.86, 0.56 - shift]], 20, 28),
            'middle',
          );
        break;
      }
      case 'agenda': {
        // One numbered row per section. Rows share one size, the largest from 26 down to 18 pt
        // that fits, and the rows are centered in the content area as one block.
        const items = points(page.bullets ?? []),
          n = items.length;
        if (!n) break;
        const top = 0.25 + shift,
          area = 0.85 - top,
          gap = 0.025,
          numberX = 0.065,
          textX = 0.155,
          textW = 0.945 - textX;
        const sum = (rows: number[]) => rows.reduce((a, b) => a + b, 0);
        const rowsAt = (design: number) =>
          items.map((item) => textHeight(item, textW, design) / 0.9);
        let design = 26;
        while (design > 18 && sum(rowsAt(design)) + (n - 1) * gap > area) design--;
        let rows = rowsAt(design);
        // Rows the content area cannot hold are squeezed, leaving the rest to shrink-to-fit.
        if (sum(rows) + (n - 1) * gap > area) {
          const fit = Math.max(0, area - (n - 1) * gap) / sum(rows);
          rows = rows.map((row) => row * fit);
        }
        let y = top + Math.max(0, (area - sum(rows) - (n - 1) * gap) / 2);
        items.forEach((item, i) => {
          tx(String(i + 1).padStart(2, '0'), numberX, y, textX - numberX - 0.01, rows[i], design, {
            bold: true,
            heading: false,
            color: color(accentText),
            valign: 'top',
            wrap: false,
          });
          tx(item, textX, y, textW, rows[i], design, { valign: 'top', heading: false });
          y += rows[i] + gap;
        });
        break;
      }
      case 'comparison': {
        // Two or three options as tinted cards of one height. Headings and point lists share one
        // pair of sizes across the cards; the recommended card is tinted more strongly and wears
        // a small tag on its top edge.
        const options = (page.columns ?? []).map((col) => ({
          ...col,
          bullets: points(col.bullets),
        }));
        const n = options.length;
        if (!n) break;
        const top = 0.25 + shift,
          area = 0.85 - top,
          gapX = 0.02,
          cw = (0.89 - (n - 1) * gapX) / n,
          padX = 0.015,
          inner = cw - 2 * padX,
          padTop = 0.035,
          padBottom = 0.03,
          between = 0.02;
        const innerPt = 0.9 * inner * size.width;
        const headingBlock = (design: number, factor: number) =>
          Math.max(
            ...options.map(
              (o) => lineCount(o.heading, design * scale, innerPt) * design * scale * factor,
            ),
          ) / size.height;
        const listBlock = (design: number, factor: number) =>
          Math.max(
            ...options.map((o) => (listHeight(o.bullets, innerPt, design * scale) * factor) / 1.2),
          ) / size.height;
        const {
          pair: [headingSize, pointSize],
          factor,
        } = fitSizes(
          [22, 20],
          [18, 16],
          ([heading, point], f) =>
            padTop + headingBlock(heading, f) + between + listBlock(point, f) + padBottom <= area,
        );
        const headingBox = Math.min(headingBlock(headingSize, factor), area / 3);
        const listBox = Math.max(
          0,
          Math.min(listBlock(pointSize, factor), area - padTop - headingBox - between - padBottom),
        );
        const card = padTop + headingBox + between + listBox + padBottom;
        const y = top + Math.max(0, (area - card) / 2);
        const tagLabel = t('推荐', 'Recommended');
        options.forEach((option, i) => {
          const x = 0.055 + i * (cw + gapX),
            chosen = page.recommended === i;
          rect(
            x,
            y,
            cw,
            card,
            tint(theme.accent, theme.background, chosen ? tints.chosen : tints.option),
          );
          tx(option.heading, x + padX, y + padTop, inner, headingBox, headingSize, {
            bold: true,
            heading: false,
            color: color(accentText),
            valign: 'top',
          });
          list(
            option.bullets,
            x + padX,
            y + padTop + headingBox + between,
            inner,
            listBox,
            pointSize,
            'top',
          );
          if (chosen) {
            // The tag straddles the card's top edge, clear of the heading below it.
            const tagH = 0.042,
              // Bold text runs about 15% wider than `textUnits` estimates.
              tagW = Math.min(inner, ((textUnits(tagLabel) * 13 * 1.2 + 20) * scale) / size.width);
            rect(x + padX, y - tagH / 2, tagW, tagH, color(theme.accent));
            tx(tagLabel, x + padX, y - tagH / 2, tagW, tagH, 13, {
              bold: true,
              heading: false,
              align: 'center',
              color: color(onAccent),
              wrap: false,
            });
          }
        });
        break;
      }
      case 'twoColumn': {
        const columns = (page.columns ?? []).map((col) => ({
          ...col,
          bullets: points(col.bullets),
        }));
        // Both headings share one size, the largest from 24 down to 20 pt that keeps each within
        // two lines, and one box tall enough for the longer, so neither shrinks to fit. A heading
        // on one line keeps its box of 0.09 of the page.
        const headingWidth = 0.9 * 0.42 * size.width;
        const headingLines = (design: number) =>
          Math.max(
            1,
            ...columns.map((col) => lineCount(col.heading, design * scale, headingWidth)),
          );
        const headingSize = [24, 22, 20].find((design) => headingLines(design) <= 2) ?? 20;
        const headingBox = Math.max(
          0.09,
          (headingLines(headingSize) * headingSize * scale * 1.2) / size.height + 0.02,
        );
        const listTop = headingBox + 0.04;
        const design = listSize(
          columns.map((col): [string[], number, number] => [
            col.bullets,
            0.41,
            0.43 - shift - (headingBox - 0.09),
          ]),
          18,
          24,
        );
        // Headings and lists are centered together on the taller column.
        const block =
          listTop +
          Math.max(
            0,
            ...columns.map((col) => listHeight(col.bullets, 0.41 * size.width, design * scale)),
          ) /
            size.height;
        const y = 0.27 + shift + Math.max(0, (0.56 - shift - block) / 2);
        columns.forEach((col, i) => {
          const x = 0.055 + i * 0.46;
          tx(col.heading, x, y, 0.42, headingBox, headingSize, {
            color: color(accentText),
            bold: true,
          });
          list(col.bullets, x, y + listTop, 0.41, 0.83 - y - listTop, design, 'top');
        });
        break;
      }
      case 'metrics': {
        // Each metric sits on a tinted card. Cards share one height and one inner layout, so
        // values, labels and details line up across the row, and the row is centered.
        const items = page.metrics ?? [],
          n = items.length;
        if (!n) break;
        const top = 0.25 + shift,
          bottom = 0.85,
          pad = 0.03,
          padX = 0.015,
          gap = 0.02;
        const cw = 0.89 / n - 0.025,
          inner = cw - 2 * padX,
          innerPt = inner * size.width;
        /** Estimated height of a block of text as a fraction of the page (see `fitSizes`). */
        const block = (values: string[], design: number, factor: number) =>
          Math.max(
            0,
            ...values
              .filter(Boolean)
              .map((value) => lineCount(value, design * scale, innerPt) * design * scale * factor),
          ) / size.height;
        const values = items.map((item) =>
          Math.min(n > 3 ? 40 : 50, innerPt / scale / Math.max(1, textUnits(item.value))),
        );
        const labels = items.map((item) => item.label),
          details = items.map((item) => item.detail),
          hasDetails = details.some(Boolean);
        const valueAt = (factor: number) => (Math.max(...values) * scale * factor) / size.height;
        const roomAt = (factor: number) => bottom - top - 2 * pad - valueAt(factor) - gap;
        const {
          pair: [labelSize, detailSize],
          factor,
        } = fitSizes(
          [23, 17],
          [20, 15],
          ([label, detail], f) =>
            block(labels, label, f) + (hasDetails ? gap + block(details, detail, f) : 0) <=
            roomAt(f),
        );
        const valueBlock = valueAt(factor),
          room = roomAt(factor);
        const labelBlock = Math.min(block(labels, labelSize, factor), room);
        const detailBlock = hasDetails
          ? Math.max(0, Math.min(block(details, detailSize, factor), room - labelBlock - gap))
          : 0;
        const card =
          2 * pad + valueBlock + gap + labelBlock + (detailBlock ? gap + detailBlock : 0);
        const y = top + (bottom - top - card) / 2;
        items.forEach((item, i) => {
          const x = 0.055 + i * (0.89 / n);
          rect(x, y, cw, card, tint(theme.accent, theme.background, tints.card));
          tx(item.value, x + padX, y + pad, inner, valueBlock, values[i], {
            color: color(accentText),
            bold: true,
            wrap: false,
            heading: values[i] >= 28,
            title: false,
          });
          const labelTop = y + pad + valueBlock + gap;
          tx(item.label, x + padX, labelTop, inner, labelBlock, labelSize, {
            bold: true,
            valign: 'top',
          });
          if (item.detail && detailBlock)
            tx(item.detail, x + padX, labelTop + labelBlock + gap, inner, detailBlock, detailSize, {
              valign: 'top',
            });
        });
        break;
      }
      case 'process': {
        // Steps size their text to its content (stepping down together until it fits) and sit
        // centered in the content area as one group.
        const items = page.steps ?? [],
          n = items.length;
        if (!n) break;
        const top = 0.25 + shift,
          area = 0.85 - top;
        /** Estimated height of a text block as a fraction of the page (see `fitSizes`). */
        const block = (value: string, design: number, width: number, factor: number) =>
          value
            ? (lineCount(value, design * scale, width * size.width) * design * scale * factor) /
              size.height
            : 0;
        if (page.arrangement === 'stackSteps') {
          // Rows of number, title and detail, each as tall as its content. Gaps between rows
          // close from 3% to 1% of the page before the text gets smaller.
          const rowsAt = ([title, detail]: [number, number], factor: number) =>
            items.map((item) =>
              Math.max(
                (22 * scale * factor) / size.height,
                block(item.title, title, 0.29, factor),
                block(item.detail, detail, 0.49, factor),
              ),
            );
          const sum = (rows: number[]) => rows.reduce((a, b) => a + b, 0);
          const {
            pair: [titleSize, detailSize],
            factor,
          } = fitSizes(
            [21, 18],
            [18, 15],
            (pair, f) => sum(rowsAt(pair, f)) + (n - 1) * 0.01 <= area,
          );
          let rows = rowsAt([titleSize, detailSize], factor);
          if (sum(rows) + (n - 1) * 0.01 > area) {
            const fit = (area - (n - 1) * 0.01) / sum(rows);
            rows = rows.map((row) => row * fit);
          }
          const gap = n > 1 ? Math.min(0.03, Math.max(0.01, (area - sum(rows)) / (n - 1))) : 0;
          let y = top + (area - sum(rows) - (n - 1) * gap) / 2;
          items.forEach((item, i) => {
            tx(String(i + 1), 0.06, y, 0.055, rows[i], 22, {
              bold: true,
              color: color(accentText),
              valign: 'top',
            });
            tx(item.title, 0.135, y, 0.29, rows[i], titleSize, { bold: true, valign: 'top' });
            tx(item.detail, 0.445, y, 0.49, rows[i], detailSize, { valign: 'top' });
            y += rows[i] + gap;
          });
          break;
        }
        // Numbered circles on a connector, each step's title and detail directly beneath.
        const column = 0.89 / n,
          cw = column - 0.02,
          circle = (0.44 * scale) / h,
          gap = 0.02,
          inner = 0.01;
        const titles = (design: number, factor: number) =>
          Math.max(...items.map((item) => block(item.title, design, cw, factor)));
        const details = (design: number, factor: number) =>
          Math.max(...items.map((item) => block(item.detail, design, cw, factor)));
        const {
          pair: [titleSize, detailSize],
          factor,
        } = fitSizes([22, 17], [18, 15], ([title, detail], f) => {
          const rest = details(detail, f);
          return circle + gap + titles(title, f) + (rest ? inner + rest : 0) <= area;
        });
        const titleBlock = Math.min(titles(titleSize, factor), area - circle - gap);
        const detailBlock = Math.max(
          0,
          Math.min(details(detailSize, factor), area - circle - gap - titleBlock - inner),
        );
        const height = circle + gap + titleBlock + (detailBlock ? inner + detailBlock : 0);
        const y = top + (area - height) / 2,
          radius = 0.22 * scale;
        if (n > 1)
          elements.push({
            kind: 'line',
            box: { x: 0.055 * w + radius, y: y * h + radius, w: (n - 1) * column * w, h: 0 },
            color: color(theme.accent),
            width: 1.5,
          });
        items.forEach((item, i) => {
          const x = 0.055 + i * column;
          elements.push({
            kind: 'ellipse',
            box: { x: x * w, y: y * h, w: 0.44 * scale, h: 0.44 * scale },
            fill: color(theme.accent),
          });
          tx(String(i + 1), x, y, (0.44 * scale) / w, circle, 18, {
            align: 'center',
            color: color(onAccent),
            bold: true,
          });
          tx(item.title, x, y + circle + gap, cw, titleBlock, titleSize, {
            bold: true,
            valign: 'top',
          });
          if (item.detail && detailBlock)
            tx(item.detail, x, y + circle + gap + titleBlock + inner, cw, detailBlock, detailSize, {
              valign: 'top',
            });
        });
        break;
      }
      case 'image': {
        const material = context.materials.find((m) => m.id === page.imageId);
        const box = {
          x: (page.arrangement === 'imageRight' && page.bullets?.length ? 0.42 : 0.055) * w,
          y: (0.25 + shift) * h,
          w: (page.bullets?.length ? 0.52 : 0.89) * w,
          h: (0.59 - shift) * h,
        };
        if (material?.image) {
          const image = material.image;
          const ratio = Math.min(box.w / image.width, box.h / image.height);
          const iw = image.width * ratio,
            ih = image.height * ratio;
          elements.push({
            kind: 'image',
            box: { x: box.x + (box.w - iw) / 2, y: box.y + (box.h - ih) / 2, w: iw, h: ih },
            data: image.data,
            alt: material.name,
          });
        } else
          problem(
            t(
              `${name}的图片已不可用，请重新选择。`,
              `${name}’s image is no longer available. Choose it again.`,
            ),
            box,
          );
        if (page.bullets?.length)
          list(
            points(page.bullets),
            page.arrangement === 'imageRight' ? 0.055 : 0.62,
            0.27 + shift,
            0.32,
            0.56 - shift,
            listSize([[points(page.bullets), 0.32, 0.56 - shift]], 18, 24),
            'middle',
          );
        break;
      }
      case 'chart': {
        const unit = page.chart?.unit;
        const drawn = drawChart({
          x: 0.065 * w,
          y: (0.25 + shift) * h,
          w: 0.87 * w,
          h: (0.59 - shift) * h,
        });
        if (drawn && unit)
          tx(t(`单位：${unit}`, `Unit: ${unit}`), 0.7, 0.205 + shift, 0.24, 0.035, 11, {
            align: 'right',
          });
        break;
      }
      case 'dashboard': {
        // Key figures as cards in one row, then the chart under its name, with the takeaways in a
        // tinted column beside it. What a slide leaves out leaves its room to the rest.
        const items = page.metrics ?? [],
          takeaways = points(page.bullets ?? []),
          n = items.length;
        const bottom = 0.85,
          gapX = 0.02,
          gapY = 0.03,
          padX = 0.015,
          padY = 0.022;
        // Its cards hold the page together, so they show in the quietest style too.
        const panel = tint(theme.accent, theme.background, Math.max(tints.card, 0.07));
        let y = 0.25 + shift;
        if (n) {
          const cw = (0.89 - (n - 1) * gapX) / n,
            inner = cw - 2 * padX,
            innerPt = 0.9 * inner * size.width;
          /** The tallest of these texts at `design` points, as a fraction of the page. */
          const rows = (texts: string[], design: number, factor: number) =>
            Math.max(
              0,
              ...texts
                .filter(Boolean)
                .map(
                  (value) => lineCount(value, design * scale, innerPt) * design * scale * factor,
                ),
            ) / size.height;
          // One size for the figures, so the row reads as a row. Bold digits run a little wide.
          const valueSize = Math.min(
            36,
            ...items.map(({ value }) => innerPt / scale / Math.max(1, textUnits(value) * 1.05)),
          );
          const valueBox = (valueSize * scale * 1.25) / size.height;
          const labels = items.map(({ label }) => label),
            details = items.map(({ detail }) => detail);
          const most = 0.27;
          const {
            pair: [labelSize, detailSize],
            factor,
          } = fitSizes(
            [18, 14],
            [14, 11],
            ([label, detail], f) =>
              2 * padY + valueBox + rows(labels, label, f) + rows(details, detail, f) <= most,
          );
          const room = most - 2 * padY - valueBox;
          const labelBox = Math.min(rows(labels, labelSize, factor), 0.6 * room);
          const detailBox = Math.min(rows(details, detailSize, factor), room - labelBox);
          const card = 2 * padY + valueBox + labelBox + detailBox;
          items.forEach((item, i) => {
            const x = 0.055 + i * (cw + gapX);
            rect(x, y, cw, card, panel);
            const text = { heading: false, valign: 'top' as const };
            tx(item.value, x + padX, y + padY, inner, valueBox, valueSize, {
              ...text,
              bold: true,
              color: color(accentText),
              wrap: false,
            });
            tx(item.label, x + padX, y + padY + valueBox, inner, labelBox, labelSize, {
              ...text,
              bold: true,
            });
            if (item.detail)
              tx(
                item.detail,
                x + padX,
                y + padY + valueBox + labelBox,
                inner,
                detailBox,
                detailSize,
                { ...text, color: mutedInk },
              );
          });
          y += card + gapY;
        }
        const aside = takeaways.length ? 0.31 : 0;
        const chartW = 0.89 - (aside ? aside + gapX : 0),
          nameBox = 0.045;
        const table = drawChart({
          x: 0.055 * w,
          y: (y + nameBox) * h,
          w: chartW * w,
          h: (bottom - y - nameBox) * h,
        });
        if (table) {
          // The slide's title says the point, so the chart says what it measures.
          const { series, unit } = page.chart!;
          const shown = series.length === 1 ? table.headers[series[0]] : table.name;
          tx(
            !unit || shown.includes(unit) ? shown : t(`${shown}（${unit}）`, `${shown} (${unit})`),
            0.055,
            y,
            chartW,
            nameBox,
            14,
            { bold: true, heading: false, color: mutedInk },
          );
        }
        if (aside) {
          const x = 0.945 - aside,
            inner = aside - 2 * padX,
            height = bottom - y;
          rect(x, y, aside, height, panel);
          list(
            takeaways,
            x + padX,
            y + padY,
            inner,
            height - 2 * padY,
            listSize([[takeaways, inner, height - 2 * padY]], 14, 20),
            'middle',
          );
        }
        break;
      }
      case 'table': {
        const table = tables.find((x) => x.id === page.tableId);
        const box = { x: 0.055 * w, y: (0.26 + shift) * h, w: 0.89 * w, h: (0.57 - shift) * h };
        if (!table) {
          problem(t(`${name}的数据表已不可用。`, `${name}’s table is no longer available.`), box);
          break;
        }
        const cellWidth = (0.89 * size.width) / table.headers.length - 12;
        const rows = [table.headers, ...table.rows];
        const rowHeights = (font: number) =>
          rows.map(
            (row) =>
              Math.max(
                ...row.map((v) =>
                  String(v ?? '')
                    .split('\n')
                    .reduce(
                      (n, line) => n + Math.max(1, Math.ceil((textUnits(line) * font) / cellWidth)),
                      0,
                    ),
                ),
              ) *
                font *
                1.3 +
              12,
          );
        let tableFont = Math.max(12, 17 * scale),
          heights = rowHeights(tableFont);
        while (
          tableFont > 12 &&
          heights.reduce((a, b) => a + b, 0) > (0.57 - shift) * size.height
        ) {
          tableFont = Math.max(12, tableFont - 1);
          heights = rowHeights(tableFont);
        }
        if (heights.reduce((a, b) => a + b, 0) > (0.57 - shift) * size.height)
          problems.push(
            t(
              `第 ${index + 1} 页表格文字过密，无法保持 12 磅以上字号。请精简素材表格或改为文字总结后重新生成。`,
              `The table on slide ${index + 1} is too dense to maintain 12 pt text. Simplify the table or request a summary and generate again.`,
            ),
          );
        elements.push({
          kind: 'table',
          box,
          headers: table.headers,
          rows: table.rows.map((row) => row.map((v) => String(v ?? ''))),
          fontSize: tableFont,
          colW: Array(table.headers.length).fill((0.89 * w) / table.headers.length),
          rowH: heights.map((value) => value / 72),
          font: face([table.headers, ...table.rows].flat().join(''), false),
          ink: color(theme.ink),
          headerFill: color(theme.accent),
          headerInk: color(onAccent),
          bodyFill: theme.headingFont ? color(theme.background) : 'FFFFFF',
          line: chartLines(theme).grid,
        });
        break;
      }
    }
  }
  // Footers line up with the slide's text: a template's title, the classic cover's text beside its
  // band, the large-type block (statements, sections, bold and minimal covers) or the margin.
  const classicCover =
    (page.layout === 'cover' || page.layout === 'closing') && style === 'classic';
  const largeType =
    !classicCover && ['cover', 'closing', 'statement', 'section'].includes(page.layout);
  const footerX = templateLayout
      ? templateLayout.title.x
      : classicCover
        ? 0.42
        : largeType
          ? 0.1
          : 0.055,
    footerW = templateLayout
      ? templateLayout.title.w - 0.1
      : classicCover
        ? 0.43
        : largeType
          ? 0.745
          : 0.79;
  const sourceNames = page.sources
    .map((id) => context.materials.find((m) => m.id === id)?.name)
    .filter(Boolean);
  const cited =
    sourceNames.length > 0 &&
    t(`来源：${sourceNames.join(' · ')}`, `Sources: ${sourceNames.join(' · ')}`);
  const joins = theme.footer !== undefined;
  const lastLine = joins
    ? [theme.footer, cited].filter(Boolean).join(' · ')
    : cited || t('请核对内容与数据', 'Verify the content and data');
  if (lastLine)
    tx(lastLine, footerX, templateLayout ? templateLayout.footer : 0.925, footerW, 0.035, 9, {
      color: footerInk ? color(footerInk) : mutedInk,
    });
  // The number of a slide among those that join says nothing about its place in the deck.
  if (!joins)
    tx(
      `${index + 1} / ${total}`,
      templateLayout ? templateLayout.title.x + templateLayout.title.w - 0.085 : 0.86,
      templateLayout ? templateLayout.footer : 0.925,
      0.085,
      0.035,
      10,
      { align: 'right', ...(footerInk && { color: color(footerInk) }) },
    );
  return {
    elements,
    problems,
    notes:
      joins && !cited
        ? page.notes
        : t(
            `${page.notes}\n\n素材来源：${sourceNames.join('；') || '未引用素材，请核实事实。'}`,
            `${page.notes}
Sources: ${sourceNames.join('; ') || 'No sources cited. Verify the facts.'}`,
          ),
  };
}
