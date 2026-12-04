import {
  A,
  P,
  R,
  OfficePackage,
  base64,
  child,
  nodes,
  relPath,
  resolvePart,
  unpack,
} from './package-xml';
import { colorResolver, notTemplate, presentationParts } from './template-theme';
import type { PageSize, TemplatePlaceholders } from './types';
import type { SceneBox } from './slide-scene';

/** A box in fractions of the page. */
export type Box = { x: number; y: number; w: number; h: number };
/** Template art to draw in the preview. Boxes are in inches; element colours are RRGGBB. */
export type ArtElement =
  | { kind: 'image'; box: SceneBox; data: string }
  | { kind: 'rect' | 'ellipse'; box: SceneBox; fill: string }
  | { kind: 'line'; box: SceneBox; color: string; width: number }
  | {
      kind: 'text';
      box: SceneBox;
      text: string;
      fontSize: number;
      fontFace: string;
      color: string;
      bold?: boolean;
    };
/** A layout's background (colours are #RRGGBB) and art, master art first. */
export interface ArtSlide {
  background?:
    | { kind: 'solid'; color: string }
    | { kind: 'gradient'; from: string; to: string }
    | { kind: 'picture'; data: string };
  elements: ArtElement[];
}
/**
 * Where generated content goes: the template's title and body area, and the placeholders of its
 * title slide and Section Header with the text colours they show ('#RRGGBB').
 */
export interface TemplateFrame {
  content: Box;
  cover?: TemplatePlaceholders;
  section?: TemplatePlaceholders;
}
/** A template to build decks inside: the template without its slides, plus what to draw. */
export interface TemplateArt {
  bytes: Uint8Array<ArrayBuffer>;
  size: PageSize;
  /** Layout parts for content slides, cover and closing slides, and section slides. */
  layouts: { content: string; cover: string; section: string };
  frame: TemplateFrame;
  art: { content: ArtSlide; cover: ArtSlide; section: ArtSlide };
}

const EMU = 914400;
const MAIN_PRESENTATION =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  webp: 'image/webp',
};
type Emu = Box;
type Resolve = (el?: Element | null) => string | undefined;

function xfrmBox(xfrm?: Element): Emu | undefined {
  const off = child(xfrm, A, 'off'),
    ext = child(xfrm, A, 'ext');
  if (!off || !ext) return;
  const [x, y, w, h] = [
    off.getAttribute('x'),
    off.getAttribute('y'),
    ext.getAttribute('cx'),
    ext.getAttribute('cy'),
  ].map(Number);
  return [x, y, w, h].every(Number.isFinite) ? { x, y, w, h } : undefined;
}
const inches = (b: Emu): SceneBox => ({ x: b.x / EMU, y: b.y / EMU, w: b.w / EMU, h: b.h / EMU });
const isPlaceholder = (shape: Element) =>
  Boolean(shape.firstElementChild && nodes(shape.firstElementChild, P, 'ph').length);

/** A shape's placeholder type (obj when the type is absent); undefined when it is no placeholder. */
function placeholderType(sp: Element) {
  const ph = child(child(child(sp, P, 'nvSpPr'), P, 'nvPr'), P, 'ph');
  return ph && (ph.getAttribute('type') || 'obj');
}

/** Placeholder boxes of a master or layout, by placeholder type. */
function placeholders(doc: Document) {
  return nodes(doc, P, 'sp').flatMap((sp) => {
    const type = placeholderType(sp);
    return type ? [{ type, box: xfrmBox(child(child(sp, P, 'spPr'), A, 'xfrm')) }] : [];
  });
}

function dataUrl(pkg: OfficePackage, part: string, id: string | null) {
  const target = pkg.target(part, id);
  const type = target && IMAGE_TYPES[target.split('.').pop()!.toLowerCase()];
  const bytes = target && pkg.files[target];
  return type && bytes ? `data:${type};base64,${base64(bytes)}` : undefined;
}

function backgroundOf(pkg: OfficePackage, part: string, resolve: Resolve): ArtSlide['background'] {
  const bg = child(nodes(pkg.doc(part), P, 'cSld')[0], P, 'bg');
  if (!bg) return;
  const bgPr = child(bg, P, 'bgPr');
  const solid = resolve(child(bgPr, A, 'solidFill')?.firstElementChild);
  if (solid) return { kind: 'solid', color: solid };
  const gradFill = child(bgPr, A, 'gradFill');
  const stops = gradFill ? nodes(gradFill, A, 'gs').map((gs) => resolve(gs.firstElementChild)) : [];
  const [from, to] = [stops[0], stops[stops.length - 1]];
  if (stops.length >= 2 && from && to) return { kind: 'gradient', from, to };
  const blip = nodes(child(bgPr, A, 'blipFill') ?? bg, A, 'blip')[0];
  const data =
    child(bgPr, A, 'blipFill') && blip && dataUrl(pkg, part, blip.getAttributeNS(R, 'embed'));
  if (data) return { kind: 'picture', data };
  const referenced = resolve(child(bg, P, 'bgRef')?.firstElementChild);
  return referenced ? { kind: 'solid', color: referenced } : undefined;
}

/** Collects drawable art from a shape tree, mapping group children through their transforms. */
function collect(
  pkg: OfficePackage,
  part: string,
  tree: Element,
  resolve: Resolve,
  font: string,
  place: (b: Emu) => Emu,
  out: ArtElement[],
) {
  for (const shape of Array.from(tree.children)) {
    const kind = shape.localName;
    if (kind === 'grpSp') {
      const x = child(child(shape, P, 'grpSpPr'), A, 'xfrm');
      const outer = xfrmBox(x);
      const chOff = child(x, A, 'chOff'),
        chExt = child(x, A, 'chExt');
      const [cx, cy, cw, ch] = [
        chOff?.getAttribute('x'),
        chOff?.getAttribute('y'),
        chExt?.getAttribute('cx'),
        chExt?.getAttribute('cy'),
      ].map(Number);
      const inner =
        outer && cw > 0 && ch > 0
          ? (b: Emu) =>
              place({
                x: outer.x + ((b.x - cx) * outer.w) / cw,
                y: outer.y + ((b.y - cy) * outer.h) / ch,
                w: (b.w * outer.w) / cw,
                h: (b.h * outer.h) / ch,
              })
          : place;
      collect(pkg, part, shape, resolve, font, inner, out);
      continue;
    }
    if (!['pic', 'sp', 'cxnSp'].includes(kind) || isPlaceholder(shape)) continue;
    const spPr = child(shape, P, 'spPr');
    const raw = xfrmBox(child(spPr, A, 'xfrm'));
    if (!raw) continue;
    const box = inches(place(raw));
    if (kind === 'pic') {
      const blip = nodes(shape, A, 'blip')[0];
      const data = blip && dataUrl(pkg, part, blip.getAttributeNS(R, 'embed'));
      if (data) out.push({ kind: 'image', box, data });
      continue;
    }
    const geometry = child(spPr, A, 'prstGeom')?.getAttribute('prst') || '';
    if (kind === 'cxnSp' || geometry === 'line' || geometry.startsWith('straightConnector')) {
      const ln = child(spPr, A, 'ln');
      const color = resolve(child(ln, A, 'solidFill')?.firstElementChild);
      if (color)
        out.push({
          kind: 'line',
          box: { ...box, h: 0 },
          color: color.slice(1),
          width: Number(ln?.getAttribute('w') || 12700) / 12700,
        });
      continue;
    }
    const fill = resolve(child(spPr, A, 'solidFill')?.firstElementChild);
    if (fill)
      out.push({ kind: geometry === 'ellipse' ? 'ellipse' : 'rect', box, fill: fill.slice(1) });
    const body = child(shape, P, 'txBody');
    const text = body
      ? nodes(body, A, 'p')
          .map((p) =>
            nodes(p, A, 't')
              .map((t) => t.textContent)
              .join(''),
          )
          .join('\n')
      : '';
    if (text.trim()) {
      const run = nodes(body!, A, 'rPr')[0] ?? nodes(body!, A, 'defRPr')[0];
      const face = child(run, A, 'latin')?.getAttribute('typeface');
      out.push({
        kind: 'text',
        box,
        text,
        fontSize: Number(run?.getAttribute('sz') || 1800) / 100,
        fontFace: face && !face.startsWith('+') ? face : font,
        color: (resolve(child(run, A, 'solidFill')?.firstElementChild) ?? '#000000').slice(1),
        ...(run?.getAttribute('b') === '1' && { bold: true }),
      });
    }
  }
}

/** The template without its slides: slide lists, sections and anything only slides reached. */
function withoutSlides(pkg: OfficePackage, main: string) {
  const presentation = pkg.edit(main);
  const unrelate = (part: string, id: string | null) => {
    const rels = pkg.edit(relPath(part));
    for (const r of Array.from(rels.documentElement.children))
      if (r.getAttribute('Id') === id) r.remove();
  };
  for (const entry of nodes(presentation, P, 'sldId')) {
    unrelate(main, entry.getAttributeNS(R, 'id'));
    entry.remove();
  }
  nodes(presentation, P, 'custShowLst').forEach((e) => e.remove());
  Array.from(presentation.getElementsByTagNameNS('*', 'sectionLst')).forEach((e) =>
    (e.parentElement?.localName === 'ext' ? e.parentElement : e).remove(),
  );
  // viewProps can list slides for the outline view.
  for (const r of pkg.rels(main).filter((r) => r.getAttribute('Type') === R + '/viewProps')) {
    const view = pkg.target(main, r.getAttribute('Id'));
    if (!view || !pkg.has(view)) continue;
    nodes(pkg.edit(view), P, 'sldLst').forEach((e) => e.remove());
    for (const link of pkg.rels(view).filter((x) => x.getAttribute('Type') === R + '/slide'))
      unrelate(view, link.getAttribute('Id'));
  }
  const reachable = new Set<string>();
  const visit = (part: string) => {
    for (const r of pkg.rels(part)) {
      if (r.getAttribute('TargetMode') === 'External') continue;
      const target = resolvePart(part, r.getAttribute('Target')!);
      if (!reachable.has(target) && pkg.has(target)) {
        reachable.add(target);
        visit(target);
      }
    }
  };
  visit('');
  for (const path of pkg.paths())
    if (path !== '[Content_Types].xml' && !path.endsWith('.rels') && !reachable.has(path)) {
      pkg.remove(path);
      pkg.remove(relPath(path));
    }
  const types = pkg.edit('[Content_Types].xml');
  for (const entry of Array.from(types.documentElement.children)) {
    const name = entry.getAttribute('PartName');
    if (name === '/' + main) entry.setAttribute('ContentType', MAIN_PRESENTATION);
    else if (name && !pkg.has(name.slice(1))) entry.remove();
  }
  return new Uint8Array(pkg.pack());
}

/**
 * Reads what a template contributes beyond colours and fonts: its layouts for content and cover
 * slides, where content goes, and the master and layout art to draw. Undefined when the template
 * has no art to carry (no shapes outside placeholders and no picture or gradient background).
 */
export async function readTemplateArt(file: Blob): Promise<TemplateArt | undefined> {
  let pkg: OfficePackage;
  try {
    pkg = new OfficePackage(unpack(new Uint8Array(await file.arrayBuffer())));
  } catch (error) {
    if (error instanceof Error && /路径|解压|150 MB|path|expanded/i.test(error.message))
      throw error;
    throw notTemplate();
  }
  const { main, master } = presentationParts(pkg);
  const colors = colorResolver(pkg, master);
  if (!colors) return undefined;
  const sz = nodes(pkg.doc(main), P, 'sldSz')[0];
  const [cx, cy] = [sz?.getAttribute('cx'), sz?.getAttribute('cy')].map(Number);
  const size = { width: cx / 12700, height: cy / 12700 };
  if (![size.width, size.height].every((n) => Number.isFinite(n) && n >= 200 && n <= 4000))
    return undefined;

  const masterDoc = pkg.doc(master);
  const layouts = nodes(masterDoc, P, 'sldLayoutId').flatMap((entry) => {
    const path = pkg.target(master, entry.getAttributeNS(R, 'id'));
    return path && pkg.has(path)
      ? [{ path, type: pkg.doc(path).documentElement.getAttribute('type') || '' }]
      : [];
  });
  const pick = (...types: string[]) =>
    types.map((type) => layouts.find((l) => l.type === type)).find(Boolean);
  const content = pick('titleOnly', 'obj', 'tx') ?? layouts[0];
  if (!content) return undefined;
  const cover = pick('title') ?? content;
  // Section slides use the Section Header, else they are content slides.
  const section = pick('secHead') ?? content;

  const masterBoxes = placeholders(masterDoc);
  const box = (path: string, ...types: string[]) => {
    const own = placeholders(pkg.doc(path));
    for (const type of types) {
      const found = own.find((p) => p.type === type);
      if (found?.box) return found.box;
      if (found) {
        // A layout placeholder without a position inherits the master's of the same kind.
        const inherited = masterBoxes.find((p) =>
          type === 'title' || type === 'ctrTitle' ? p.type === 'title' : p.type === 'body',
        );
        if (inherited?.box) return inherited.box;
      }
    }
  };
  const fraction = (b: Emu): Box => ({ x: b.x / cx, y: b.y / cy, w: b.w / cx, h: b.h / cy });
  const contentBoxes = [
    box(content.path, 'title') ?? masterBoxes.find((p) => p.type === 'title')?.box,
    box(content.path, 'body', 'obj') ?? masterBoxes.find((p) => p.type === 'body')?.box,
  ].filter((b): b is Emu => Boolean(b));
  const union = contentBoxes.length
    ? (() => {
        const left = Math.min(...contentBoxes.map((b) => b.x)),
          top = Math.min(...contentBoxes.map((b) => b.y));
        return {
          x: left,
          y: top,
          w: Math.max(...contentBoxes.map((b) => b.x + b.w)) - left,
          h: Math.max(...contentBoxes.map((b) => b.y + b.h)) - top,
        };
      })()
    : { x: 0, y: 0, w: cx, h: cy };
  /**
   * A layout's title and subtitle placeholders as page fractions, with the text colours it shows
   * in them: the placeholder's own (its list style or its sample text), else the master's text
   * style, through the layout's colour map. Without a subtitle placeholder, the subtitle under the
   * title takes the title's colour.
   */
  const placeholdersOf = (
    path: string,
    titleTypes: string[],
    subtitleTypes: string[],
  ): TemplatePlaceholders | undefined => {
    const titleBox = box(path, ...titleTypes);
    if (!titleBox) return undefined;
    const subtitleBox = box(path, ...subtitleTypes);
    const resolver = colorResolver(pkg, master, path) ?? colors;
    const shapes = nodes(pkg.doc(path), P, 'sp');
    const textColor = (types: string[], style: 'titleStyle' | 'bodyStyle') => {
      const shape = types
        .map((type) => shapes.find((sp) => placeholderType(sp) === type))
        .find(Boolean);
      const body = child(shape, P, 'txBody');
      const level = (list?: Element) => child(child(list, A, 'lvl1pPr'), A, 'defRPr');
      const sources = [
        level(child(body, A, 'lstStyle')),
        ...(body ? [...nodes(body, A, 'rPr'), ...nodes(body, A, 'endParaRPr')] : []),
        level(nodes(masterDoc, P, style)[0]),
      ];
      for (const props of sources) {
        const value = resolver.resolve(child(props, A, 'solidFill')?.firstElementChild);
        if (value) return value;
      }
    };
    const titleColor = textColor(titleTypes, 'titleStyle'),
      subtitleColor = subtitleBox && textColor(subtitleTypes, 'bodyStyle');
    return {
      title: fraction(titleBox),
      ...(subtitleBox && { subtitle: fraction(subtitleBox) }),
      ...(titleColor && { titleColor }),
      ...(subtitleColor && { subtitleColor }),
    };
  };
  const coverPlaceholders = placeholdersOf(cover.path, ['ctrTitle', 'title'], ['subTitle']);
  const sectionPlaceholders =
    section !== content ? placeholdersOf(section.path, ['title'], ['body']) : undefined;
  const frame: TemplateFrame = {
    content: fraction(union),
    ...(coverPlaceholders && { cover: coverPlaceholders }),
    ...(sectionPlaceholders && { section: sectionPlaceholders }),
  };

  const theme = pkg.doc(colors.themePart);
  const font =
    child(nodes(theme, A, 'minorFont')[0], A, 'latin')?.getAttribute('typeface') || 'system-ui';
  const artOf = (path: string): ArtSlide => {
    const elements: ArtElement[] = [];
    const layout = pkg.doc(path);
    const tree = (doc: Document) => nodes(nodes(doc, P, 'cSld')[0], P, 'spTree')[0];
    if (layout.documentElement.getAttribute('showMasterSp') !== '0' && tree(masterDoc))
      collect(pkg, master, tree(masterDoc), colors.resolve, font, (b) => b, elements);
    if (tree(layout)) collect(pkg, path, tree(layout), colors.resolve, font, (b) => b, elements);
    const background =
      backgroundOf(pkg, path, colors.resolve) ?? backgroundOf(pkg, master, colors.resolve);
    return { ...(background && { background }), elements };
  };
  const contentArt = artOf(content.path);
  const art = {
    content: contentArt,
    cover: artOf(cover.path),
    section: section === content ? contentArt : artOf(section.path),
  };
  const hasArt = [art.content, art.cover, art.section].some(
    (slide) => slide.elements.length || (slide.background && slide.background.kind !== 'solid'),
  );
  if (!hasArt) return undefined;
  return {
    bytes: withoutSlides(pkg, main),
    size,
    layouts: { content: content.path, cover: cover.path, section: section.path },
    frame,
    art,
  };
}
