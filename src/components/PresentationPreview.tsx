import { chartPalette } from '../presentation/design-themes';
import { englishCount } from './presentation-runtime';
import { t, getUiLanguage } from '../i18n';
import type { ChartData, ChartKind, PresentationTheme } from '../presentation/types';
import { CHART_LABELS } from '../presentation/charts';
import { clipToWidth, textUnits } from '../presentation/text-width';

export function ChartPreview({
  data,
  kind,
  unit = '',
  theme,
  large = false,
}: {
  data: ChartData;
  kind: ChartKind;
  unit?: string;
  theme?: PresentationTheme;
  /** On a card in the pane, about half as wide as the drawing: labels twice the size a slide
      has, fewer of them, and each cut to the room it has. */
  large?: boolean;
}) {
  const palette = chartPalette(theme),
    labelColor = theme?.ink || '#526359';
  const values = data.series.flatMap((s) => s.values).filter((v): v is number => v !== null),
    low = Math.min(0, ...values),
    high = Math.max(0, ...values),
    span = high - low || 1;
  // The plot starts after its longest label: the values of columns and lines, the names of bars.
  const left = large ? 92 : 55,
    barLeft = large ? 170 : 105,
    top = large ? 36 : 30;
  const y = (v: number) => 220 - ((v - low) / span) * (220 - top),
    n = data.categories.length,
    x = (i: number) => left + ((i + 0.5) * (505 - left)) / n;
  const horizontalX = (v: number) => barLeft + ((v - low) / span) * (505 - barLeft);
  const fontSize = large ? 22 : undefined;
  // Every how many categories one is named, and the name in the room that leaves.
  const step = Math.ceil(n / (large ? (kind === 'bar' ? 8 : 5) : 12));
  const named = (category: string, most: number) => {
    if (!large) return category.length > most ? `${category.slice(0, most - 1)}…` : category;
    const room = (kind === 'bar' ? barLeft - 12 : ((505 - left) / n) * Math.min(step, n) - 10) / 22;
    return textUnits(category) <= room ? category : `${clipToWidth(category, room - 1)}…`;
  };
  const label = (v: number) =>
    unit === '%'
      ? `${(v * 100).toFixed(1)}%`
      : new Intl.NumberFormat(getUiLanguage(), {
          maximumFractionDigits: 2,
          notation: 'compact',
        }).format(v);
  let angle = -Math.PI / 2;
  const pie = kind === 'pie' || kind === 'doughnut';
  return (
    <figure className="chart-preview" data-theme="light">
      <svg
        viewBox="0 0 560 290"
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
            if (share === 1)
              return (
                <circle key={i} cx="280" cy="140" r="104" fill={palette[i % palette.length]} />
              );
            return (
              <path
                key={i}
                d={`M280,140 L${280 + Math.cos(start) * 104},${140 + Math.sin(start) * 104} A104,104 0 ${large} 1 ${280 + Math.cos(end) * 104},${140 + Math.sin(end) * 104} Z`}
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
                  y1="25"
                  y2="238"
                  stroke="#DDE5DE"
                />
                <text
                  x={horizontalX(low + t * span)}
                  y={large ? 266 : 258}
                  textAnchor="middle"
                  fontSize={fontSize ?? 11}
                  fill={labelColor}
                >
                  {label(low + t * span)}
                </text>
              </g>
            ))}
            <line x1={horizontalX(0)} x2={horizontalX(0)} y1="25" y2="238" stroke="#738579" />
            {data.categories.map((category, i) => (
              <g key={i}>
                {i % step === 0 && (
                  <text
                    x={barLeft - 7}
                    y={25 + ((i + 0.5) * 213) / n + (large ? 8 : 3)}
                    textAnchor="end"
                    fontSize={fontSize ?? 10}
                    fill={labelColor}
                  >
                    {named(category, 8)}
                  </text>
                )}
                {data.series.map((series, j) => {
                  const v = series.values[i];
                  return v === null ? null : (
                    <rect
                      key={j}
                      x={Math.min(horizontalX(0), horizontalX(v))}
                      y={25 + (i * 213 + 22 + (j * 169) / data.series.length) / n}
                      width={Math.abs(horizontalX(v) - horizontalX(0))}
                      height={Math.max(0.5, 155 / n / data.series.length)}
                      fill={palette[j]}
                    >
                      <title>
                        {category} · {series.name}
                        {t('：', ': ')}
                        {label(v)}
                      </title>
                    </rect>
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
                  x2="505"
                  y1={y(low + t * span)}
                  y2={y(low + t * span)}
                  stroke="#DDE5DE"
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
            <line x1={left} x2="505" y1={y(0)} y2={y(0)} stroke="#738579" />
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
                        x={x(i) - 170 / n + (s * 340) / n / data.series.length}
                        y={Math.min(y(v), y(0))}
                        width={Math.max(1, 320 / n / data.series.length)}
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
              </g>
            ))}
            {data.categories.map(
              (c, i) =>
                i % step === 0 && (
                  <text
                    key={i}
                    x={x(i)}
                    y={large ? 252 : 243}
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
        {kind === 'doughnut' && <circle cx="280" cy="140" r="58" fill="#FAFCF9" />}
      </svg>
      <figcaption>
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
    </figure>
  );
}
