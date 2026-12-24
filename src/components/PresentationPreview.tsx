import { Fragment } from 'react';
import { chartPalette, contrast, DEFAULT_THEME } from '../presentation/design-themes';
import { englishCount } from './presentation-runtime';
import { t, getUiLanguage } from '../i18n';
import type { ChartData, ChartKind, PresentationTheme } from '../presentation/types';
import { CHART_LABELS } from '../presentation/charts';
import { chartLines, tint } from '../presentation/slide-scene';
import { clipToWidth, textUnits } from '../presentation/text-width';

/** Where a chart's parts go, in the drawing's own units. */
function measures(
  names: string[],
  large: boolean,
  box: { width: number; height: number } | undefined,
) {
  if (!box)
    return {
      width: 560,
      height: 290,
      right: 505,
      // The plot starts after its longest label: the values of columns and lines, bars' names.
      left: large ? 92 : 55,
      barLeft: large ? 170 : 105,
      barRight: 505,
      top: large ? 36 : 30,
      bottom: 220,
      barTop: 25,
      barBottom: 238,
      names: large ? 252 : 243,
      barValues: large ? 266 : 258,
      radius: 104,
      centre: 140,
      hole: 58,
    };
  const { width, height } = box;
  const radius = Math.max(10, Math.min(width, height) / 2 - 6);
  return {
    width,
    height,
    right: width - 10,
    left: 46,
    // Bars start after their longest name.
    barLeft: Math.min(110, width * 0.28, 14 + 11 * Math.max(...names.map(textUnits))),
    barRight: width - 46,
    top: 18,
    bottom: height - 20,
    barTop: 4,
    barBottom: height - 20,
    names: height - 5,
    barValues: height - 5,
    radius,
    centre: height / 2,
    hole: radius * 0.56,
  };
}

export function ChartPreview({
  data,
  kind,
  unit = '',
  theme = DEFAULT_THEME,
  large = false,
  box,
}: {
  data: ChartData;
  kind: ChartKind;
  unit?: string;
  /** The look of the slide it goes on. */
  theme?: PresentationTheme;
  /** On a card in the pane, about half as wide as the drawing: labels twice the size a slide
      has, fewer of them, and each cut to the room it has. */
  large?: boolean;
  /** On a slide: the space the exported chart fills, in points, so words keep their size. */
  box?: { width: number; height: number };
}) {
  const { ink: labelColor, background } = theme;
  // On a card, a page that is nearly white would only be a faint box, so it has the card's white.
  const page = !box && contrast(background, '#FFFFFF') >= 1.05;
  const palette = chartPalette(theme);
  const pie = kind === 'pie' || kind === 'doughnut';
  // The exported chart has a legend only where colours need one.
  const legend = !box || pie || data.series.length > 1;
  const at = measures(
    data.categories,
    large,
    box && { ...box, height: box.height - (legend ? 22 : 0) },
  );
  const lines = chartLines(theme);
  // A card draws a slide's chart at about half its size, where the axis needs more ink.
  const grid = `#${lines.grid}`,
    axis = `#${box ? lines.axis : tint(labelColor, background, 0.6)}`;
  const values = data.series.flatMap((s) => s.values).filter((v): v is number => v !== null),
    low = Math.min(0, ...values),
    high = Math.max(0, ...values),
    span = high - low || 1;
  const { left, right, barLeft, barTop } = at,
    barHeight = at.barBottom - barTop;
  const n = data.categories.length,
    slot = (right - left) / n;
  const y = (v: number) => at.bottom - ((v - low) / span) * (at.bottom - at.top),
    x = (i: number) => left + (i + 0.5) * slot;
  const horizontalX = (v: number) => barLeft + ((v - low) / span) * (at.barRight - barLeft);
  const fontSize = large ? 22 : box ? 11 : undefined;
  // Every how many categories one is named, and the name in the room that leaves.
  const fits = large
    ? kind === 'bar'
      ? 8
      : 5
    : box
      ? kind === 'bar'
        ? barHeight / 15
        : (right - left) / 48
      : 12;
  const step = Math.ceil(n / Math.max(1, Math.floor(fits)));
  const named = (category: string, most: number) => {
    if (!fontSize) return category.length > most ? `${category.slice(0, most - 1)}…` : category;
    const room =
      (kind === 'bar' ? barLeft - 12 : slot * Math.min(step, n) - (large ? 10 : 6)) / fontSize;
    return textUnits(category) <= room ? category : `${clipToWidth(category, room - 1)}…`;
  };
  const label = (v: number) =>
    unit === '%'
      ? `${(v * 100).toFixed(1)}%`
      : new Intl.NumberFormat(getUiLanguage(), {
          maximumFractionDigits: 2,
          notation: 'compact',
        }).format(v);
  // The export labels its values while there are few; on a slide the preview does too.
  const labelled = Boolean(box) && n <= 8;
  const digits = values.every(Number.isInteger) ? 0 : 2;
  const exact = (v: number) =>
    unit === '%'
      ? label(v)
      : v.toLocaleString(getUiLanguage(), {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
        });
  const value = (v: number, across: number, down: number, anchor: 'start' | 'middle' | 'end') => (
    <text
      className="chart-value"
      x={across}
      y={down}
      textAnchor={anchor}
      fontSize={fontSize}
      fill={labelColor}
    >
      {exact(v)}
    </text>
  );
  let angle = -Math.PI / 2;
  return (
    <figure
      className={'chart-preview' + (page ? ' on-page' : '')}
      data-theme="light"
      style={page ? { background } : undefined}
    >
      <svg
        viewBox={`0 0 ${at.width} ${at.height}`}
        role="img"
        aria-label={t(
          `${data.categories.length} 个分类、${data.series.length} 个系列的${kind === 'line' ? '折线' : pie ? '占比' : '条形'}图预览`,
          `${CHART_LABELS[kind]} chart preview with ${englishCount(data.categories.length, 'category', 'categories')} and ${data.series.length} series`,
        )}
      >
        {pie ? (
          data.series[0].values.map((value, i) => {
            const share = (value || 0) / values.reduce((a, b) => a + b, 0);
            const start = angle;
            angle += share * Math.PI * 2;
            const end = angle,
              large = share > 0.5 ? 1 : 0;
            const { radius, centre } = at,
              middle = at.width / 2;
            const edge = (a: number) =>
              `${middle + Math.cos(a) * radius},${centre + Math.sin(a) * radius}`;
            if (share === 1)
              return (
                <circle
                  key={i}
                  cx={middle}
                  cy={centre}
                  r={radius}
                  fill={palette[i % palette.length]}
                />
              );
            return (
              <path
                key={i}
                d={`M${middle},${centre} L${edge(start)} A${radius},${radius} 0 ${large} 1 ${edge(end)} Z`}
                fill={palette[i % palette.length]}
              >
                <title>
                  {data.categories[i]}
                  {t('：', ': ')}
                  {label(value || 0)}
                </title>
              </path>
            );
          })
        ) : kind === 'bar' ? (
          <>
            {[0, 0.5, 1].map((t) => (
              <g key={t}>
                <line
                  x1={horizontalX(low + t * span)}
                  x2={horizontalX(low + t * span)}
                  y1={barTop}
                  y2={at.barBottom}
                  stroke={grid}
                />
                <text
                  x={horizontalX(low + t * span)}
                  y={at.barValues}
                  textAnchor="middle"
                  fontSize={fontSize ?? 11}
                  fill={labelColor}
                >
                  {label(low + t * span)}
                </text>
              </g>
            ))}
            <line
              x1={horizontalX(0)}
              x2={horizontalX(0)}
              y1={barTop}
              y2={at.barBottom}
              stroke={axis}
            />
            {data.categories.map((category, i) => (
              <g key={i}>
                {i % step === 0 && (
                  <text
                    x={barLeft - 7}
                    y={barTop + ((i + 0.5) * barHeight) / n + (large ? 8 : 3)}
                    textAnchor="end"
                    fontSize={fontSize ?? 10}
                    fill={labelColor}
                  >
                    {named(category, 8)}
                  </text>
                )}
                {data.series.map((series, j) => {
                  const v = series.values[i];
                  if (v === null) return null;
                  const start =
                    barTop + (barHeight / n) * (i + 0.103 + (j * 0.793) / data.series.length);
                  const thick = Math.max(0.5, (0.728 * barHeight) / n / data.series.length);
                  return (
                    <g key={j}>
                      <rect
                        x={Math.min(horizontalX(0), horizontalX(v))}
                        y={start}
                        width={Math.abs(horizontalX(v) - horizontalX(0))}
                        height={thick}
                        fill={palette[j]}
                      >
                        <title>
                          {category} · {series.name}
                          {t('：', ': ')}
                          {label(v)}
                        </title>
                      </rect>
                      {labelled &&
                        value(
                          v,
                          horizontalX(v) + (v < 0 ? -4 : 4),
                          start + thick / 2 + 4,
                          v < 0 ? 'end' : 'start',
                        )}
                    </g>
                  );
                })}
              </g>
            ))}
          </>
        ) : (
          <>
            {[0, 0.5, 1].map((t) => (
              <g key={t}>
                <line
                  x1={left}
                  x2={right}
                  y1={y(low + t * span)}
                  y2={y(low + t * span)}
                  stroke={grid}
                />
                <text
                  x={left - 6}
                  y={y(low + t * span) + (large ? 8 : 4)}
                  textAnchor="end"
                  fontSize={fontSize ?? 11}
                  fill={labelColor}
                >
                  {label(low + t * span)}
                </text>
              </g>
            ))}
            <line x1={left} x2={right} y1={y(0)} y2={y(0)} stroke={axis} />
            {data.series.map((series, s) => (
              <g key={s}>
                {kind === 'line' ? (
                  <>
                    {series.values.map((v, i) =>
                      v !== null && i > 0 && series.values[i - 1] !== null ? (
                        <line
                          key={i}
                          x1={x(i - 1)}
                          y1={y(series.values[i - 1]!)}
                          x2={x(i)}
                          y2={y(v)}
                          stroke={palette[s]}
                          strokeWidth="2.5"
                        />
                      ) : null,
                    )}
                    {series.values.map((v, i) =>
                      v !== null ? (
                        <circle key={i} cx={x(i)} cy={y(v)} r="3.5" fill={palette[s]}>
                          <title>
                            {data.categories[i]} · {series.name}
                            {t('：', ': ')}
                            {label(v)}
                          </title>
                        </circle>
                      ) : null,
                    )}
                  </>
                ) : (
                  series.values.map((v, i) =>
                    v === null ? null : (
                      <rect
                        key={i}
                        x={x(i) + slot * ((s * 0.756) / data.series.length - 0.378)}
                        y={Math.min(y(v), y(0))}
                        width={Math.max(1, (0.711 * slot) / data.series.length)}
                        height={Math.max(0.6, Math.abs(y(v) - y(0)))}
                        fill={palette[s]}
                      >
                        <title>
                          {data.categories[i]} · {series.name}
                          {t('：', ': ')}
                          {label(v)}
                        </title>
                      </rect>
                    ),
                  )
                )}
                {labelled &&
                  series.values.map((v, i) =>
                    v === null ? null : (
                      <Fragment key={i}>
                        {value(
                          v,
                          kind === 'line'
                            ? x(i)
                            : x(i) + slot * (((s + 0.47) * 0.756) / data.series.length - 0.378),
                          y(v) + (v < 0 ? 13 : -5),
                          'middle',
                        )}
                      </Fragment>
                    ),
                  )}
              </g>
            ))}
            {data.categories.map(
              (c, i) =>
                i % step === 0 && (
                  <text
                    key={i}
                    x={x(i)}
                    y={at.names}
                    fontSize={fontSize ?? 10}
                    textAnchor="middle"
                    fill={labelColor}
                  >
                    {named(c, 7)}
                  </text>
                ),
            )}
          </>
        )}
        {kind === 'doughnut' && (
          <circle
            cx={at.width / 2}
            cy={at.centre}
            r={at.hole}
            fill={box || page ? background : '#FFFFFF'}
          />
        )}
      </svg>
      {legend && (
        <figcaption style={{ color: labelColor, ...(box && { fontSize }) }}>
          {pie
            ? data.categories.map((c, i) => (
                <span key={i}>
                  <i style={{ backgroundColor: palette[i % palette.length] }} />
                  {c} ·{' '}
                  {(
                    ((data.series[0].values[i] || 0) / values.reduce((a, b) => a + b, 0)) *
                    100
                  ).toFixed(1)}
                  %
                </span>
              ))
            : data.series.map((s, i) => (
                <span key={i}>
                  <i style={{ backgroundColor: palette[i] }} />
                  {s.name}
                </span>
              ))}
        </figcaption>
      )}
    </figure>
  );
}
