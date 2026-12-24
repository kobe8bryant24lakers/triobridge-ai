import { memo, useLayoutEffect, useMemo, useRef, useState, type CSSProperties } from 'react';
import { layoutSlide, type SceneElement, type SlideScene } from '../presentation/slide-scene';
import type {
  DeckSlide,
  MaterialContext,
  PageSize,
  PresentationTheme,
} from '../presentation/types';
import type { ArtSlide } from '../presentation/template-art';
import { ChartPreview } from './PresentationPreview';
import { fillStyle } from './SlideBackground';
import './slide-canvas.css';

interface Props {
  page: DeckSlide;
  index: number;
  total: number;
  context: MaterialContext;
  theme: PresentationTheme;
  size: PageSize;
  /** Thumbnails: hidden from assistive technology and drawn without text nodes. */
  decorative?: boolean;
  label?: string;
  /** Lists the reasons the export would refuse this slide under the drawing. */
  showProblems?: boolean;
  /** Exposes the slide title as a heading, for the one large preview a page shows. */
  titleHeading?: boolean;
  /** A template's background and art, drawn under the slide. */
  art?: ArtSlide;
  /** A section slide's number among the deck's section slides (see `sectionNumber`). */
  section?: number;
}

const px = (inches: number) => inches * 72;
const hex = (value: string) => (value.startsWith('#') ? value : '#' + value);
const MAX_SHRINK_STEPS = 10;

/** Text in a thumbnail is drawn from an attribute, so it never duplicates page text. */
function Words({ text, decorative }: { text: string; decorative?: boolean }) {
  return decorative ? <span data-text={text} /> : <span>{text}</span>;
}

function Element({
  element: e,
  decorative,
  titleHeading,
  theme,
}: {
  element: SceneElement;
  decorative?: boolean;
  titleHeading?: boolean;
  theme: PresentationTheme;
}) {
  const box: CSSProperties = {
    left: px(e.box.x),
    top: px(e.box.y),
    width: px(e.box.w),
    height: px(e.box.h),
  };
  switch (e.kind) {
    case 'text':
      return (
        <div
          className="slide-canvas-text"
          data-size={e.fontSize}
          {...(titleHeading &&
            !decorative &&
            e.name === 'TrioBridge Title' && { role: 'heading', 'aria-level': 3 })}
          style={{
            ...box,
            fontSize: e.fontSize,
            fontFamily: `"${e.fontFace}", system-ui, sans-serif`,
            color: hex(e.color),
            fontWeight: e.bold ? 700 : 400,
            textAlign: e.align ?? 'left',
            justifyContent: e.valign === 'top' ? 'flex-start' : 'center',
            whiteSpace: e.wrap === false ? 'nowrap' : 'pre-wrap',
            ...(e.list && ({ '--slide-bullet': hex(e.list.color) } as CSSProperties)),
          }}
        >
          {e.list ? (
            // Spacing is in em, so it shrinks with the text, as PowerPoint's auto-fit does.
            <ul
              className="slide-canvas-list"
              style={{ paddingLeft: `${e.list.indent / e.fontSize}em` }}
            >
              {e.list.items.map((item, i) => (
                <li
                  key={i}
                  style={
                    i < e.list!.items.length - 1
                      ? { marginBottom: `${e.list!.space / e.fontSize}em` }
                      : undefined
                  }
                >
                  <Words text={item} decorative={decorative} />
                </li>
              ))}
            </ul>
          ) : (
            <Words text={e.text} decorative={decorative} />
          )}
        </div>
      );
    case 'rect':
    case 'ellipse':
      return (
        <div
          style={{
            ...box,
            background: hex(e.fill),
            borderRadius: e.kind === 'ellipse' ? '50%' : 0,
          }}
        />
      );
    case 'line':
      return <div style={{ ...box, height: 0, borderTop: `${e.width}px solid ${hex(e.color)}` }} />;
    case 'image':
      return (
        <img src={e.data} alt={decorative ? '' : e.alt} style={{ ...box, objectFit: 'fill' }} />
      );
    case 'chart':
      return (
        <div className="slide-canvas-chart" style={box}>
          <ChartPreview
            data={e.data}
            kind={e.type}
            unit={e.unit}
            theme={theme}
            box={{ width: px(e.box.w), height: px(e.box.h) }}
          />
        </div>
      );
    case 'table':
      return (
        <div className="slide-canvas-table" style={box}>
          <table
            style={
              {
                fontSize: e.fontSize,
                fontFamily: `"${e.font}", system-ui, sans-serif`,
                color: hex(e.ink),
                background: hex(e.bodyFill),
                '--slide-line': hex(e.line),
              } as CSSProperties
            }
          >
            <colgroup>
              {e.colW.map((width, i) => (
                <col key={i} style={{ width: px(width) }} />
              ))}
            </colgroup>
            <thead>
              <tr style={{ height: px(e.rowH[0]) }}>
                {e.headers.map((header, i) => (
                  <th key={i} style={{ background: hex(e.headerFill), color: hex(e.headerInk) }}>
                    <Words text={header} decorative={decorative} />
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {e.rows.map((row, r) => (
                <tr key={r} style={{ height: px(e.rowH[r + 1]) }}>
                  {row.map((cell, c) => (
                    <td key={c}>
                      <Words text={cell} decorative={decorative} />
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
    case 'placeholder':
      return (
        <div className="slide-canvas-placeholder" style={box}>
          <Words text={e.text} decorative={decorative} />
        </div>
      );
  }
}

/** Template art: decoration drawn under the slide, never read as slide text. */
function ArtShape({ element: e }: { element: ArtSlide['elements'][number] }) {
  const box: CSSProperties = {
    left: px(e.box.x),
    top: px(e.box.y),
    width: px(e.box.w),
    height: px(e.box.h),
  };
  switch (e.kind) {
    case 'image':
      return <img src={e.data} alt="" style={{ ...box, objectFit: 'fill' }} />;
    case 'rect':
    case 'ellipse':
      return (
        <div
          style={{
            ...box,
            background: hex(e.fill),
            borderRadius: e.kind === 'ellipse' ? '50%' : 0,
          }}
        />
      );
    case 'line':
      return <div style={{ ...box, height: 0, borderTop: `${e.width}px solid ${hex(e.color)}` }} />;
    case 'text':
      return (
        <div
          className="slide-canvas-art-text"
          style={{
            ...box,
            fontSize: e.fontSize,
            fontFamily: `"${e.fontFace}", system-ui, sans-serif`,
            color: hex(e.color),
            fontWeight: e.bold ? 700 : 400,
          }}
        >
          <Words text={e.text} decorative />
        </div>
      );
  }
}
const artBackground = (fill: NonNullable<ArtSlide['background']>): CSSProperties =>
  fill.kind === 'solid'
    ? { backgroundColor: fill.color }
    : fill.kind === 'gradient'
      ? { backgroundImage: `linear-gradient(135deg, ${fill.from}, ${fill.to})` }
      : { backgroundImage: `url("${fill.data}")`, backgroundSize: '100% 100%' };

/** Draws a laid-out scene. `SlideCanvas` lays the slide out first; tests can pass any scene. */
export function SceneCanvas({
  scene,
  page,
  context,
  theme,
  size,
  decorative,
  label,
  showProblems,
  titleHeading,
  art,
}: Omit<Props, 'index' | 'total'> & { scene: SlideScene }) {
  const frame = useRef<HTMLElement>(null);
  const stage = useRef<HTMLDivElement>(null);
  const [scale, setScale] = useState(1);
  useLayoutEffect(() => {
    const element = frame.current;
    if (!element || typeof ResizeObserver === 'undefined') return;
    const update = () => {
      if (element.clientWidth) setScale(element.clientWidth / size.width);
    };
    update();
    const observer = new ResizeObserver(update);
    observer.observe(element);
    return () => observer.disconnect();
  }, [size.width]);
  // Approximates PowerPoint's shrink-on-overflow. Unscaled layout sizes are not affected by the
  // transform; boxes without a layout height (tests) are skipped.
  useLayoutEffect(() => {
    stage.current?.querySelectorAll<HTMLElement>('.slide-canvas-text').forEach((node) => {
      const base = Number(node.dataset.size);
      node.style.fontSize = `${base}px`;
      for (
        let step = 1;
        step <= MAX_SHRINK_STEPS &&
        node.clientHeight > 0 &&
        node.scrollHeight > node.clientHeight + 1;
        step++
      )
        node.style.fontSize = `${base * 0.9 ** step}px`;
    });
  }, [scene]);
  const image = (id: string) => context.materials.find((m) => m.id === id)?.image?.data;
  return (
    <>
      <figure
        ref={frame}
        className="slide-canvas"
        data-theme="light"
        aria-label={decorative ? undefined : label}
        aria-hidden={decorative ? true : undefined}
        style={{ aspectRatio: `${size.width} / ${size.height}` }}
      >
        <div
          ref={stage}
          className="slide-canvas-stage"
          style={{
            width: size.width,
            height: size.height,
            transform: `scale(${scale})`,
            backgroundColor: theme.background,
            // A slide's own background wins; inside a template, its layout's background shows.
            ...(page.background || !art
              ? fillStyle(
                  page.background ?? theme.fill ?? { kind: 'solid', color: theme.background },
                  image,
                )
              : art.background
                ? artBackground(art.background)
                : {}),
          }}
        >
          {art && (
            <div
              className="slide-canvas-art"
              aria-hidden="true"
              style={{ left: 0, top: 0, width: size.width, height: size.height }}
            >
              {art.elements.map((element, i) => (
                <ArtShape key={i} element={element} />
              ))}
            </div>
          )}
          {scene.elements.map((element, i) => (
            <Element
              key={i}
              element={element}
              decorative={decorative}
              titleHeading={titleHeading}
              theme={theme}
            />
          ))}
        </div>
        {scene.problems.length > 0 && (
          <span className="slide-canvas-problem" title={scene.problems.join('\n')}>
            !
          </span>
        )}
      </figure>
      {showProblems && scene.problems.length > 0 && (
        <ul className="slide-canvas-problems">
          {scene.problems.map((problem) => (
            <li key={problem}>{problem}</li>
          ))}
        </ul>
      )}
    </>
  );
}

/**
 * Draws a generated slide from the same scene the PPTX export uses. The stage is laid out at
 * the slide's point size and scaled to the available width, so text wraps as it would at full
 * size. Fonts come from the browser and auto-shrink is approximated.
 */
function SlideCanvasView(props: Props) {
  const { page, index, total, context, theme, size, section } = props;
  const scene = useMemo(
    () => layoutSlide(page, index, total, context, theme, size, section),
    [page, index, total, context, theme, size, section],
  );
  return <SceneCanvas {...props} scene={scene} />;
}

export const SlideCanvas = memo(SlideCanvasView);
