import { unzipSync, type Unzipped } from 'fflate';
import { t } from '../i18n';
import { readableOn } from './design-themes';
import { A, P, R, OfficePackage, child, nodes } from './package-xml';
import type { BackgroundFill, PageSize, PresentationTheme } from './types';

/** A company template's theme, read locally from a .pptx or .potx. */
export interface TemplateTheme {
  name: string;
  theme: PresentationTheme;
  /** The template's slide size in points, when it is one the renderer supports. */
  size?: PageSize;
}

const MAIN_TYPES = ['presentation', 'template', 'slideshow'].map(
  (kind) => `application/vnd.openxmlformats-officedocument.presentationml.${kind}.main+xml`,
);
export const notTemplate = () =>
  Error(
    t(
      '这不是 PowerPoint 演示稿或模板（.pptx、.potx）。',
      'This is not a PowerPoint presentation or template (.pptx, .potx).',
    ),
  );
const noTheme = () =>
  Error(t('模板中没有可读取的主题。', 'The template has no theme that can be read.'));

/** Extracts only the parts a theme needs, so templates heavy with media stay cheap to read. */
function themeParts(bytes: Uint8Array): Unzipped {
  return unzipSync(bytes, {
    filter: (f) => {
      const wanted =
        /^(?:\[Content_Types\]\.xml|_rels\/\.rels)$/.test(f.name) ||
        /(?:^|\/)(?:presentation\.xml|_rels\/presentation\.xml\.rels)$/.test(f.name) ||
        /(?:^|\/)(?:slideMasters|theme)\/(?:_rels\/)?[^/]+\.(?:xml|rels)$/.test(f.name);
      if (!wanted) return false;
      if (f.name.startsWith('/') || f.name.includes('\\') || f.name.split('/').includes('..'))
        throw Error(t('文件部件路径无效。', 'Invalid package part path.'));
      if (f.originalSize > 10_000_000)
        throw Error(t('文件解压后过大。', 'The expanded package is too large.'));
      return true;
    },
  });
}

const hex = (value?: string | null) =>
  value && /^[0-9A-F]{6}$/i.test(value) ? '#' + value.toUpperCase() : undefined;
const fontName = (value?: string | null) => {
  const name = value?.trim();
  return name && name.length <= 80 && !/[\u0000-\u001F]/.test(name) ? name : undefined;
};

/** Applies a colour's luminance modulation and offset (as PowerPoint does, in HSL). */
function luminance(color: string, el: Element) {
  const mod = child(el, A, 'lumMod')?.getAttribute('val'),
    off = child(el, A, 'lumOff')?.getAttribute('val');
  if (!mod && !off) return color;
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(color.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b),
    min = Math.min(r, g, b),
    l = (max + min) / 2,
    d = max - min;
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
  const h =
    d === 0 ? 0 : max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  const next = Math.min(
    1,
    Math.max(0, l * (mod ? Number(mod) / 100000 : 1) + (off ? Number(off) / 100000 : 0)),
  );
  const c = (1 - Math.abs(2 * next - 1)) * s,
    x = c * (1 - Math.abs((h % 2) - 1)),
    m = next - c / 2;
  const [r1, g1, b1] =
    h < 1
      ? [c, x, 0]
      : h < 2
        ? [x, c, 0]
        : h < 3
          ? [0, c, x]
          : h < 4
            ? [0, x, c]
            : h < 5
              ? [x, 0, c]
              : [c, 0, x];
  return (
    '#' +
    [r1, g1, b1]
      .map((v) =>
        Math.round((v + m) * 255)
          .toString(16)
          .padStart(2, '0'),
      )
      .join('')
      .toUpperCase()
  );
}

/** The main part and first slide master of a presentation or template package. */
export function presentationParts(pkg: OfficePackage) {
  if (!pkg.has('_rels/.rels') || !pkg.has('[Content_Types].xml')) throw notTemplate();
  const rel = pkg.rels('').find((r) => r.getAttribute('Type') === R + '/officeDocument');
  const main = rel ? pkg.target('', rel.getAttribute('Id')) : undefined;
  if (!main || !pkg.has(main) || !MAIN_TYPES.includes(pkg.contentType(main) || ''))
    throw notTemplate();
  const masterId = nodes(pkg.doc(main), P, 'sldMasterId')[0];
  const master = masterId ? pkg.target(main, masterId.getAttributeNS(R, 'id')) : undefined;
  if (!master || !pkg.has(master)) throw noTheme();
  return { main, master };
}

/**
 * Resolves DrawingML colours against a master's theme: sRGB, system and scheme colours (through the
 * master's colour map, or `layout`'s override of it) with luminance adjustments. Undefined when the
 * master has no colour scheme.
 */
export function colorResolver(pkg: OfficePackage, master: string, layout?: string) {
  const themeRel = pkg.rels(master).find((r) => r.getAttribute('Type') === R + '/theme');
  const themePart = themeRel ? pkg.target(master, themeRel.getAttribute('Id')) : undefined;
  if (!themePart || !pkg.has(themePart)) return undefined;
  const scheme = nodes(pkg.doc(themePart), A, 'clrScheme')[0];
  if (!scheme) return undefined;
  const slot = (key: string) => {
    const value = child(scheme, A, key)?.firstElementChild;
    return hex(value?.getAttribute(value.localName === 'sysClr' ? 'lastClr' : 'val'));
  };
  // A layout may remap background and text colours, as dark title slides often do.
  const map =
    (layout && nodes(pkg.doc(layout), A, 'overrideClrMapping')[0]) ||
    nodes(pkg.doc(master), P, 'clrMap')[0];
  const standard: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
  const mapped = (key: string) => map?.getAttribute(key) || standard[key] || key;
  const resolve = (el?: Element | null): string | undefined => {
    if (!el) return;
    const base =
      el.localName === 'srgbClr'
        ? hex(el.getAttribute('val'))
        : el.localName === 'sysClr'
          ? hex(el.getAttribute('lastClr'))
          : el.localName === 'schemeClr'
            ? slot(mapped(el.getAttribute('val') || ''))
            : undefined;
    return base && luminance(base, el);
  };
  return { slot, mapped, resolve, themePart };
}

/**
 * Reads a template's theme: background and text colours through the master's colour map, the six
 * accents, heading and body fonts with their East Asian fonts, the master background and the slide
 * size. Anything the template does not set keeps `current`, except East Asian fonts, which are left
 * unset so the Latin font is used.
 */
export async function readTemplateTheme(
  file: Blob,
  name: string,
  current: PresentationTheme,
): Promise<TemplateTheme> {
  if (file.size > 150_000_000) throw Error(t('文件超过 150 MB。', 'File exceeds 150 MB.'));
  let pkg: OfficePackage;
  try {
    pkg = new OfficePackage(themeParts(new Uint8Array(await file.arrayBuffer())));
  } catch (error) {
    if (error instanceof Error && /路径|解压|path|expanded/i.test(error.message)) throw error;
    throw notTemplate();
  }
  const { main, master } = presentationParts(pkg);
  const presentation = pkg.doc(main);
  const colors = colorResolver(pkg, master);
  if (!colors) throw noTheme();
  const { slot, mapped, resolve, themePart } = colors;
  const themeDoc = pkg.doc(themePart),
    masterDoc = pkg.doc(master);

  const bg = child(nodes(masterDoc, P, 'cSld')[0], P, 'bg');
  const bgPr = child(bg, P, 'bgPr');
  const solid = resolve(child(bgPr, A, 'solidFill')?.firstElementChild);
  // A gradient keeps its first and last stops; a picture background is not carried.
  const gradFill = child(bgPr, A, 'gradFill');
  const stops = gradFill ? nodes(gradFill, A, 'gs').map((gs) => resolve(gs.firstElementChild)) : [];
  const [first, last] = [stops[0], stops[stops.length - 1]];
  const gradient: BackgroundFill | undefined =
    stops.length >= 2 && first && last ? { kind: 'gradient', from: first, to: last } : undefined;
  const referenced = resolve(child(bg, P, 'bgRef')?.firstElementChild);
  const background =
    solid ||
    (gradient?.kind === 'gradient' ? gradient.from : undefined) ||
    referenced ||
    slot(mapped('bg1')) ||
    current.background;

  const fonts = (tag: 'majorFont' | 'minorFont') => {
    const group = nodes(themeDoc, A, tag)[0];
    const script = (code: string) =>
      Array.from(group?.children ?? []).find(
        (e) => e.localName === 'font' && e.getAttribute('script') === code,
      );
    return {
      latin: fontName(child(group, A, 'latin')?.getAttribute('typeface')),
      ea:
        fontName(child(group, A, 'ea')?.getAttribute('typeface')) ||
        fontName(script('Hans')?.getAttribute('typeface')) ||
        fontName(script('Hant')?.getAttribute('typeface')),
    };
  };
  const major = fonts('majorFont'),
    minor = fonts('minorFont');
  const titleStyle = nodes(nodes(masterDoc, P, 'titleStyle')[0] ?? masterDoc, A, 'lvl1pPr')[0];
  const titleInk = resolve(
    child(child(titleStyle, A, 'defRPr'), A, 'solidFill')?.firstElementChild,
  );
  const palette = ['accent3', 'accent4', 'accent5', 'accent6']
    .map(slot)
    .filter((c): c is string => Boolean(c));

  const sz = nodes(presentation, P, 'sldSz')[0];
  const width = Number(sz?.getAttribute('cx')) / 12700,
    height = Number(sz?.getAttribute('cy')) / 12700;
  const size = [width, height].every((n) => Number.isFinite(n) && n >= 200 && n <= 4000)
    ? { width, height }
    : undefined;

  const {
    fill: _fill,
    fontEa: _ea,
    headingFontEa: _headingEa,
    titleInk: _titleInk,
    ...rest
  } = current;
  const theme: PresentationTheme = {
    ...rest,
    background,
    ink: readableOn(background, slot(mapped('tx1')) || current.ink),
    accent: slot('accent1') || current.accent,
    secondary: slot('accent2') || current.secondary,
    font: minor.latin || current.font,
    headingFont: major.latin || minor.latin || current.headingFont || current.font,
    ...(palette.length ? { palette } : {}),
    ...(minor.ea ? { fontEa: minor.ea } : {}),
    ...(major.ea ? { headingFontEa: major.ea } : {}),
    ...(gradient ? { fill: gradient } : {}),
    ...(titleInk ? { titleInk } : {}),
  };
  return { name, theme, ...(size ? { size } : {}) };
}
