import { fieldLimits, LAYOUT_FIELDS } from '../../presentation/content';
import type { SlideLayout } from '../../presentation/types';

// A model that writes slides forgets the chart its layout needs, gives five figures where four
// fit, or writes a figure as a number. None of that is worth another answer: the slide gets the
// layout that shows what it holds, and as much of it as fits. Words left over go to the notes.

type Written = Record<string, unknown>;
interface Column {
  heading: string;
  bullets: string[];
}

/** The names models give our layouts, without spaces and marks. */
const LAYOUTS: Record<string, SlideLayout> = {
  title: 'cover',
  titleslide: 'cover',
  end: 'closing',
  thanks: 'closing',
  bullet: 'bullets',
  list: 'bullets',
  twocolumns: 'twoColumn',
  columns: 'twoColumn',
  metric: 'metrics',
  kpi: 'metrics',
  kpis: 'metrics',
  steps: 'process',
  timeline: 'process',
  roadmap: 'process',
  flow: 'process',
  picture: 'image',
  quote: 'statement',
  contents: 'agenda',
  divider: 'section',
  compare: 'comparison',
  options: 'comparison',
};
for (const layout of Object.keys(LAYOUT_FIELDS) as SlideLayout[])
  LAYOUTS[layout.toLowerCase()] = layout;
const [MOST_FIGURES, MOST_STEPS] = [4, 5];
const [TITLE, SUBTITLE, VALUE, DETAIL] = [64, 180, 16, 80];

export const fieldsOf = (value: unknown): Written =>
  value && typeof value === 'object' && !Array.isArray(value) ? (value as Written) : {};
/** A text, however it is written: as a number, or in an object of its own. */
function words(value: unknown): string {
  if (typeof value === 'string') return value.trim();
  if (typeof value === 'number') return String(value);
  const { title, heading, label, name, value: figure, text, detail } = fieldsOf(value);
  const [head, said, more] = [title ?? heading ?? label ?? name, figure ?? text, detail].map(plain);
  const chinese = /[\u3400-\u9fff]/.test(head + said + more);
  // “Revenue: 15 million, after 12 million”, and “Rents: may rise”.
  const after = [said, more].filter(Boolean);
  const rest = after.join(head ? (chinese ? '，' : ', ') : chinese ? '：' : ': ');
  return [head, rest].filter(Boolean).join(chinese ? '：' : ': ');
}
function plain(value: unknown): string {
  if (typeof value === 'string' || typeof value === 'number') return String(value).trim();
  // A title with its font and size, as an object has them.
  const { text } = fieldsOf(value);
  return typeof text === 'string' ? text.trim() : '';
}
const listOf = (value: unknown): unknown[] =>
  Array.isArray(value) ? value : value === undefined || value === null ? [] : [value];
export const textsOf = (value: unknown): string[] => listOf(value).map(words).filter(Boolean);
/** The layout that a name means, ours or another. */
export const layoutNamed = (name: unknown): SlideLayout | undefined =>
  LAYOUTS[
    plain(name)
      .toLowerCase()
      .replace(/[^a-z]/g, '')
  ];
/** 10 of "10 万", 1250.5 of "1,250.5". What has no figure stays as it is, to be refused. */
function figure(value: unknown): unknown {
  if (typeof value !== 'string') return value;
  const found = /-?\d+(?:\.\d+)?/.exec(value.replace(/(\d)[,，](?=\d{3})/g, '$1'));
  return found ? Number(found[0]) : value;
}
/** Two texts as one, with a full stop between them where the first has no end of its own. */
const joined = (first: string, second: string) =>
  !first || !second
    ? first || second
    : /[。.!！?？；;]$/.test(first)
      ? first + second
      : first + (/[\u3400-\u9fff]/.test(first + second) ? '。' : '. ') + second;

/**
 * A text cut where a part of it ends, within `max` characters, and what comes after. One that has
 * no such place stays whole. A figure ends at the first place, other texts at the last.
 */
export function cut(text: string, max: number, where: 'first' | 'last' = 'last'): [string, string] {
  if (text.length <= max) return [text, ''];
  const ends: [head: string, rest: string][] = [];
  for (const { 0: mark, index } of text.matchAll(/[，,；;：:。.!！?？、（(]/g)) {
    // Not the comma of 1,250 or the point of 4.5.
    if (/^\d[,.:]\d$/.test(text.slice(index - 1, index + 2))) continue;
    const bracket = /[（(]/.test(mark);
    ends.push([text.slice(0, index).trim(), text.slice(bracket ? index : index + 1).trim()]);
  }
  if (where === 'first' && !ends.length)
    for (const { index } of text.matchAll(/\s/g))
      ends.unshift([text.slice(0, index), text.slice(index).trim()]);
  const fitting = ends.filter(([head]) => head && head.length <= max);
  return (where === 'first' ? fitting[0] : fitting[fitting.length - 1]) ?? [text, ''];
}

/** A chart as we take one: its kind by our name, its values as numbers. */
function chartOf(value: unknown): Written | undefined {
  const chart = fieldsOf(value);
  if (chart.tableId) return chart;
  const series = listOf(chart.series ?? chart.datasets).map((one) => {
    const { name, label, values, data } = fieldsOf(one);
    return { name: plain(name ?? label), values: listOf(values ?? data).map(figure) };
  });
  const categories = listOf(chart.categories ?? chart.labels).map(plain);
  if (!series.length || !categories.length) return undefined;
  const kind = plain(chart.type).toLowerCase();
  const type =
    (/pie/.test(kind) && 'pie') ||
    (/dou?gh?nut|ring/.test(kind) && 'doughnut') ||
    (/line|area/.test(kind) && 'line') ||
    (/bar/.test(kind) && 'bar') ||
    'column';
  return {
    // A round one shows one series.
    type: series.length > 1 && /pie|doughnut/.test(type) ? 'column' : type,
    categories,
    series,
    ...(plain(chart.unit) && { unit: plain(chart.unit) }),
  };
}

/** Fields that say how a slide is made, not what it says. A chart and a table are data. */
const SILENT =
  /^(?:layout|type|kind|op|id|\w*Id|recommended|sources|background|colou?r|fill|icon|unit|arrangement|chart|table|align\w*|style|font|size)$/i;
/** Every text in what a model wrote, under whatever name. */
function allTexts(value: unknown): string[] {
  if (typeof value === 'string') return value.trim() ? [value.trim()] : [];
  if (Array.isArray(value)) return value.flatMap(allTexts);
  return Object.entries(fieldsOf(value)).flatMap(([name, one]) =>
    SILENT.test(name) ? [] : allTexts(one),
  );
}
/** Whether a slide has nothing of what its layout is there to show. */
export function saysNothing(slide: Written): boolean {
  const shown = LAYOUT_FIELDS[slide.layout as SlideLayout].filter((field) => field !== 'subtitle');
  return (
    shown.length > 0 &&
    !slide.table &&
    shown.every((field) => slide[field] === undefined || listOf(slide[field]).length === 0)
  );
}
const LIST_MARK = /^\s*(?:[-*•·]|\d{1,2}[.)、])\s*/;
/** The clauses of a text, without what separates them. */
const clauses = (text: string) =>
  text
    .split(/[，,；;：:。.!！?？、（）()\n]+/)
    .map((one) => one.replace(LIST_MARK, '').trim())
    .filter((one) => one.length > 1);

/** A slide as a model wrote it, made to fit what a slide holds, and the words that didn't. */
export function settleSlide(given: Written): { slide: Written; left: string[] } {
  const left: string[] = [];
  const written = { ...given };
  // What a slide has as a whole may be put into one of its columns.
  const inside = listOf(given.columns ?? given.options).map(fieldsOf);
  for (const part of ['chart', 'metrics', 'steps', 'table'])
    written[part] ??= inside.find((one) => one[part])?.[part];
  const over = <T>(items: T[], max: number, tell: (item: T) => string) => {
    left.push(...items.slice(max).map(tell));
    return items.slice(0, max);
  };
  const chart = chartOf(written.chart);
  const table = written.table ?? written.tableId;
  const { points, items, content, body, text: words } = written;
  let said = written.bullets ?? points ?? items ?? content ?? body ?? words;
  const named = layoutNamed(written.layout);
  // One sentence for a layout that has a line of its own is that line.
  const line = typeof said === 'string' && !said.trim().includes('\n') ? said.trim() : '';
  const under = line && named && LAYOUT_FIELDS[named].includes('subtitle') ? line : '';
  if (under) said = undefined;
  const bullets =
    typeof said === 'string'
      ? said
          .split(/\n+/)
          .map((line) => line.replace(LIST_MARK, '').trim())
          .filter(Boolean)
      : textsOf(said);
  let columns = listOf(written.columns ?? written.options).map((one): Column => {
    const { heading, title, bullets: own, points, items } = fieldsOf(one);
    return { heading: plain(heading ?? title), bullets: textsOf(own ?? points ?? items) };
  });
  const metrics = listOf(written.metrics).map((one) => {
    const { label, name, title, value, unit, detail, description } = fieldsOf(one);
    const mark = plain(unit);
    const [shown, rest] = cut(
      `${plain(value)}${mark && !plain(value).endsWith(mark) ? (mark === '%' ? '' : ' ') + mark : ''}`,
      VALUE,
      'first',
    );
    const [first, more] = cut(joined(rest, plain(detail ?? description)), DETAIL);
    if (more) left.push(more);
    return { label: plain(label ?? name ?? title), value: shown, detail: first };
  });
  const steps = listOf(written.steps).map((one) => {
    const { title, name, heading, detail, description, text } = fieldsOf(one);
    const [first, more] = cut(plain(detail ?? description ?? text), DETAIL);
    if (more) left.push(more);
    return { title: plain(title ?? name ?? heading ?? one), detail: first };
  });

  if (chart && columns.length && !bullets.length) {
    // Beside a chart there is room for a list, not for columns.
    left.push(...columns.map(({ heading }) => heading).filter(Boolean));
    bullets.push(...columns.flatMap((one) => one.bullets));
    columns = [];
  }

  // The layout that was asked for, unless another one shows what is there.
  let layout: SlideLayout;
  if (chart) layout = metrics.length || bullets.length ? 'dashboard' : 'chart';
  else if (metrics.length) layout = 'metrics';
  else if (steps.length) layout = 'process';
  else if (columns.length > 2) layout = 'comparison';
  else if (columns.length === 2) layout = named === 'comparison' ? named : 'twoColumn';
  else if (table) layout = 'table';
  else if (written.imageId) layout = 'image';
  else if (bullets.length || columns.length)
    layout = named === 'agenda' && bullets.length > 1 ? named : 'bullets';
  // With nothing to show, one that needs something is refused later on: the content is missing.
  else layout = named ?? 'statement';
  if (columns.length === 1) {
    // One side is no comparison: its points are the list.
    left.push(...[columns[0].heading].filter(Boolean));
    bullets.push(...columns[0].bullets);
    columns = [];
  }

  const limits = fieldLimits(layout);
  const [title, rest] = cut(plain(written.title), TITLE);
  const subtitle = [rest, plain(written.subtitle), under].filter(Boolean);
  const holds = LAYOUT_FIELDS[layout];
  const has = (field: string) => holds.includes(field);
  const slide: Written = { title, layout };
  if (has('subtitle')) {
    const [first, more] = cut(subtitle.shift() ?? '', SUBTITLE);
    if (first) slide.subtitle = first;
    if (more) left.push(more);
  }
  left.push(...subtitle);
  if (has('metrics')) {
    if (metrics.length)
      slide.metrics = over(metrics, MOST_FIGURES, ({ label, value, detail }) =>
        [`${label}: ${value}`, detail].filter(Boolean).join(', '),
      );
  } else left.push(...metrics.map(({ label, value }) => `${label}: ${value}`));
  const tellStep = (step: { title: string; detail: string }) =>
    [step.title, step.detail].filter(Boolean).join(': ');
  if (!has('steps')) left.push(...steps.map(tellStep));
  else if (steps.length) slide.steps = over(steps, MOST_STEPS, tellStep);
  const tellColumn = (one: Column) =>
    [one.heading, one.bullets.join('; ')].filter(Boolean).join(': ');
  if (has('columns')) {
    slide.columns = over(columns, limits.columns, tellColumn).map((one) => ({
      heading: one.heading,
      bullets: over(one.bullets, limits.columnBullets, (point) => point),
    }));
    const best = written.recommended;
    if (has('recommended') && typeof best === 'number' && best >= 0 && best < limits.columns)
      slide.recommended = best;
  } else left.push(...columns.map(tellColumn));
  if (has('bullets')) {
    if (bullets.length) slide.bullets = over(bullets, limits.bullets, (point) => point);
  } else left.push(...bullets);
  if (has('chart') && chart) slide.chart = chart;
  if (layout === 'table') {
    if (written.tableId) slide.tableId = written.tableId;
    else slide.table = written.table;
  }
  if (layout === 'image') slide.imageId = written.imageId;
  if (plain(written.notes)) slide.notes = plain(written.notes);
  if (written.background !== undefined) slide.background = written.background;
  // Nothing goes without a trace, whatever it was called.
  const there = [...allTexts(slide), ...left].join('\n');
  left.push(...allTexts(given).filter((text) => clauses(text).some((one) => !there.includes(one))));
  if (saysNothing(slide) && left.length) {
    // It has something to say, only not under a name that its layout knows.
    const said = left.splice(0, fieldLimits('bullets').bullets);
    const { notes, background } = slide;
    const list = { title, layout: 'bullets', bullets: said };
    return {
      slide: { ...list, ...(notes ? { notes } : {}), ...(background ? { background } : {}) },
      left,
    };
  }
  return { slide, left };
}
