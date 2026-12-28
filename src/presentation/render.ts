import { t, getUiLanguage } from '../i18n';
import type PptxGenJS from 'pptxgenjs';
import type {
  ChartData,
  ChartKind,
  DeckContent,
  MaterialContext,
  PageSize,
  PresentationTheme,
} from './types';
import { parseDeck } from './content';
import { writeBackground } from './package-background';
import { A, P, child, element, nodes, base64, bytes64, OfficePackage, unpack } from './package-xml';
import { parseFill } from './page-edits';
import { preserveChartData } from './chart-workbooks';
import { chartPalette, DEFAULT_THEME } from './design-themes';
import { chartLines, hasCjk, layoutSlide, sectionNumber, type SceneElement } from './slide-scene';
import { breakNotes } from './speaker-notes';
import { buildInTemplate } from './template-build';
import type { TemplateArt } from './template-art';

export { DEFAULT_THEME };
export const WIDE: PageSize = { width: 960, height: 540 };
export const STANDARD: PageSize = { width: 720, height: 540 };
const color = (s: string) => s.replace(/^#/, '');
const frameBoxes = ({ frame }: PresentationTheme) =>
  frame
    ? [
        frame.content,
        frame.cover?.title,
        frame.cover?.subtitle,
        frame.section?.title,
        frame.section?.subtitle,
      ].filter((b): b is NonNullable<typeof b> => Boolean(b))
    : [];
function validateTheme(theme: PresentationTheme, size: PageSize) {
  const fonts = [theme.font, theme.headingFont, theme.fontEa, theme.headingFontEa];
  const colors = [theme.accent, theme.ink, theme.background, ...(theme.palette ?? [])];
  if (
    !theme.font.trim() ||
    fonts.some((f) => f !== undefined && (!f.trim() || f.length > 80)) ||
    !colors.every((s) => /^#[A-F\d]{6}$/i.test(s)) ||
    [
      theme.titleInk,
      theme.frame?.cover?.titleColor,
      theme.frame?.cover?.subtitleColor,
      theme.frame?.section?.titleColor,
      theme.frame?.section?.subtitleColor,
    ].some((s) => s !== undefined && !/^#[A-F\d]{6}$/i.test(s)) ||
    (theme.style !== undefined && !['classic', 'bold', 'minimal'].includes(theme.style)) ||
    (theme.footer !== undefined && theme.footer.length > 300) ||
    !frameBoxes(theme).every(
      (b) =>
        [b.x, b.y, b.w, b.h].every((n) => Number.isFinite(n) && n >= 0) &&
        b.w > 0 &&
        b.h > 0 &&
        b.x + b.w <= 1 + 1e-9 &&
        b.y + b.h <= 1 + 1e-9,
    )
  )
    throw new Error(t('演示稿主题无效。', 'Invalid presentation theme.'));
  if (![size.width, size.height].every((n) => Number.isFinite(n) && n >= 200 && n <= 4000))
    throw new Error(t('页面尺寸不支持。', 'Unsupported slide dimensions.'));
}
export function addNativeChart(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  data: ChartData,
  kind: ChartKind,
  area: { x: number; y: number; w: number; h: number },
  theme: PresentationTheme,
  unit = '',
) {
  const type = kind === 'column' || kind === 'bar' ? pptx.ChartType.bar : pptx.ChartType[kind];
  // Axis and legend text uses a template's East Asian font when the labels are CJK.
  const labels = [...data.categories, ...data.series.map((s) => s.name)].join('');
  const font = (hasCjk(labels) && theme.fontEa) || theme.font;
  const numberFormat =
    unit === '%'
      ? '0.0%'
      : data.series.every((s) => s.values.every((v) => v === null || Number.isInteger(v)))
        ? '#,##0'
        : '#,##0.00';
  const shares = kind === 'pie' || kind === 'doughnut';
  const lines = chartLines(theme);
  const palette = chartPalette(theme).map(color);
  // The final export reconciles the chart cache and embedded workbook with these values.
  slide.addChart(
    type,
    data.series.map((s) => ({
      name: s.name,
      labels: data.categories,
      values: s.values as number[],
    })),
    {
      ...area,
      catAxisLabelFontFace: font,
      catAxisLabelFontSize: 11,
      valAxisLabelFontFace: font,
      valAxisLabelFontSize: 11,
      valAxisLabelFormatCode: numberFormat,
      // Given several, pptxgenjs paints every column of a lone series its own colour.
      chartColors: shares || data.series.length > 1 ? palette : palette.slice(0, 1),
      catAxisLabelColor: color(theme.ink),
      valAxisLabelColor: color(theme.ink),
      dataLabelColor: color(theme.ink),
      legendColor: color(theme.ink),
      showLegend: data.series.length > 1 || shares,
      legendPos: 'b',
      legendFontFace: font,
      legendFontSize: 11,
      showTitle: false,
      showPercent: shares,
      showLabel: false,
      lineDataSymbol: 'circle',
      lineDataSymbolSize: 5,
      dataLabelFormatCode: numberFormat,
      dataLabelPosition: kind === 'line' ? 't' : undefined,
      showValue: !shares && data.categories.length <= 8,
      barDir: kind === 'bar' ? 'bar' : 'col',
      barGrouping: 'clustered',
      displayBlanksAs: 'gap',
      catAxisLineColor: lines.axis,
      valAxisLineColor: lines.axis,
      valGridLine: { color: lines.grid, size: 0.5 },
    },
  );
}
/** Replays one scene element into pptxgenjs with the same options the renderer always used. */
function drawElement(
  pptx: PptxGenJS,
  s: PptxGenJS.Slide,
  e: SceneElement,
  theme: PresentationTheme,
  chartSources: ChartData[],
) {
  switch (e.kind) {
    case 'text':
      if (e.list) {
        // One paragraph per item. Spacing goes on each item but the last; pptxgenjs would copy a
        // shape-level value onto every paragraph. The bullet colour is added by `colorBullets`.
        const { items, indent, space } = e.list;
        s.addText(
          items.map((text, i) => ({
            text,
            options: {
              bullet: { indent },
              ...(i < items.length - 1 && { paraSpaceAfter: space }),
            },
          })),
          {
            ...e.box,
            fontSize: e.fontSize,
            fontFace: e.fontFace,
            lang: getUiLanguage() === 'en' ? 'en-US' : 'zh-CN',
            color: e.color,
            margin: 0,
            valign: e.valign,
            fit: 'shrink',
            objectName: e.name,
          },
        );
        return;
      }
      s.addText(e.text, {
        ...e.box,
        fontSize: e.fontSize,
        fontFace: e.fontFace,
        lang: getUiLanguage() === 'en' ? 'en-US' : 'zh-CN',
        color: e.color,
        margin: 0,
        breakLine: false,
        valign: e.valign,
        fit: 'shrink',
        objectName: e.name,
        ...(e.bold && { bold: true }),
        ...(e.align && { align: e.align }),
        ...(e.wrap === false && { wrap: false }),
      });
      return;
    case 'rect':
    case 'ellipse':
      s.addShape(e.kind === 'rect' ? pptx.ShapeType.rect : pptx.ShapeType.ellipse, {
        ...e.box,
        fill: { color: e.fill },
        line: { transparency: 100 },
      });
      return;
    case 'line':
      s.addShape(pptx.ShapeType.line, { ...e.box, line: { color: e.color, width: e.width } });
      return;
    case 'image':
      s.addImage({ data: e.data, ...e.box, altText: e.alt });
      return;
    case 'chart':
      chartSources.push(e.data);
      addNativeChart(pptx, s, e.data, e.type, e.box, theme, e.unit);
      return;
    case 'table':
      s.addTable(
        [
          e.headers.map((text) => ({
            text,
            options: { bold: true, color: e.headerInk, fill: { color: e.headerFill } },
          })),
          ...e.rows.map((row) => row.map((text) => ({ text }))),
        ],
        {
          ...e.box,
          colW: e.colW,
          rowH: e.rowH,
          fontFace: e.font,
          fontSize: e.fontSize,
          color: e.ink,
          fill: { color: e.bodyFill },
          border: { type: 'solid', color: e.line, pt: 0.5 },
          margin: 5,
          autoPage: false,
          valign: 'middle',
        },
      );
      return;
    case 'placeholder':
      // Never reached: a slide with problems is refused before it is drawn.
      return;
  }
}
/** pptxgenjs cannot colour bullets: give each bullet on the slide its list's colour. */
function colorBullets(pkg: OfficePackage, path: string, fill: string) {
  const doc = pkg.edit(path);
  for (const bullet of nodes(doc, A, 'buChar')) {
    const props = bullet.parentElement!;
    const tint = element(doc, A, 'a:buClr');
    tint.append(element(doc, A, 'a:srgbClr', { val: fill }));
    // Schema order: buClr comes before the bullet size, font and character.
    props.insertBefore(tint, child(props, A, 'buSzPct') ?? child(props, A, 'buFont') ?? bullet);
  }
}
export async function renderDeck(
  input: DeckContent,
  context: MaterialContext,
  theme: PresentationTheme = DEFAULT_THEME,
  size: PageSize = WIDE,
  /** Builds the deck inside this template, whose layouts and art the slides then use. */
  art?: TemplateArt,
): Promise<string> {
  validateTheme(theme, size);
  if (art && (art.size.width !== size.width || art.size.height !== size.height))
    throw new Error(t('页面尺寸与模板不一致。', 'The slide size does not match the template.'));
  const deck = parseDeck(JSON.stringify(input), context);
  const { default: Constructor } = await import('pptxgenjs');
  const pptx = new Constructor();
  pptx.defineLayout({ name: 'CUSTOM', width: size.width / 72, height: size.height / 72 });
  pptx.layout = 'CUSTOM';
  pptx.author = 'TrioBridge AI';
  pptx.subject = t(
    '根据所选素材生成的可编辑演示稿',
    'Editable presentation generated from selected sources',
  );
  pptx.title = deck.title;
  pptx.company = '';
  pptx.theme = { headFontFace: theme.headingFont || theme.font, bodyFontFace: theme.font };
  const chartSources: ChartData[] = [];
  const bulletColors = new Map<number, string>();
  /** The slides whose notes have several lines. */
  const spoken: number[] = [];
  for (const [index, page] of deck.slides.entries()) {
    // The scene is shared with the workbench preview; the export refuses what it reports.
    const scene = layoutSlide(
      page,
      index,
      deck.slides.length,
      context,
      theme,
      size,
      sectionNumber(deck.slides, index),
    );
    if (scene.problems.length) throw new Error(scene.problems[0]);
    const s = pptx.addSlide();
    // Inside a template, slides show their layout's background.
    if (!art) s.background = { color: color(theme.background) };
    for (const element of scene.elements) {
      drawElement(pptx, s, element, theme, chartSources);
      if (element.kind === 'text' && element.list) bulletColors.set(index, element.list.color);
    }
    s.addNotes(scene.notes);
    if (/[\r\n]/.test(scene.notes)) spoken.push(index);
  }
  const rendered = preserveChartData(
    (await pptx.write({ outputType: 'base64', compression: true })) as string,
    chartSources,
  );
  // Cover and closing slides use the template's title slide layout, and section slides its
  // Section Header (the content layout when it has none).
  const layoutOf = (index: number) => {
    const layout = deck.slides[index].layout;
    return layout === 'cover' || layout === 'closing'
      ? ('cover' as const)
      : layout === 'section'
        ? ('section' as const)
        : ('content' as const);
  };
  const finish = (output: string) => (art ? buildInTemplate(output, art, layoutOf) : output);
  // A template brings its own master background; only per-slide backgrounds are written.
  const deckFill = art ? undefined : theme.fill;
  const filled = deckFill || deck.slides.some((page) => page.background);
  if (!filled && !bulletColors.size && !spoken.length) return finish(rendered);
  const pkg = new OfficePackage(unpack(bytes64(rendered)));
  for (const index of spoken) breakNotes(pkg, `ppt/notesSlides/notesSlide${index + 1}.xml`);
  for (const [index, fill] of bulletColors)
    colorBullets(pkg, `ppt/slides/slide${index + 1}.xml`, fill);
  const images = Object.fromEntries(
    context.materials.filter((m) => m.image).map((m) => [m.id, m.image!.data]),
  );
  const cache = new Map<string, string>();
  if (deckFill) {
    const master = 'ppt/slideMasters/slideMaster1.xml';
    writeBackground(pkg, master, parseFill(deckFill), images, cache);
    for (const path of pkg.paths().filter((p) => /^ppt\/slideLayouts\/[^/]+\.xml$/.test(p)))
      child(nodes(pkg.edit(path), P, 'cSld')[0], P, 'bg')?.remove();
  }
  deck.slides.forEach((page, index) => {
    const fill = page.background ?? deckFill;
    if (fill)
      writeBackground(pkg, `ppt/slides/slide${index + 1}.xml`, parseFill(fill), images, cache);
  });
  return finish(base64(pkg.pack()));
}
export function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob),
    a = document.createElement('a');
  a.href = url;
  a.download = filename.replace(/[\\/:*?"<>|]/g, '-').slice(0, 160);
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 30_000);
}
export function presentationFile(base64: string, name: string) {
  return new File([bytes64(base64)], `${name.replace(/[\\/:*?"<>|]/g, '-').slice(0, 155)}.pptx`, {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
}
export function downloadPresentation(base64: string, name: string) {
  const file = presentationFile(base64, name);
  downloadBlob(file, file.name);
}
