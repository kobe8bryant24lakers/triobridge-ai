import type { ChatMessage, CompletionPurpose } from '../../core/types';
import { t } from '../../i18n';
import { parseDeck } from '../../presentation/content';
import {
  parsePlan,
  PLAN_LIMITS,
  planContext,
  planDeckMessages,
  planMessages,
  type DeckPlan,
  type PlanSlide,
} from '../../presentation/plan';
import { contentsOf, SLIDES_SOURCE } from '../../presentation/redesign';
import type { DeckSlide, Material, MaterialContext, MaterialTable } from '../../presentation/types';
import { readObject } from './answer';
import { lookAt, wordsOf, type DeckChange } from './changes';
import type { DeckRead } from './map';
import { partsOf, unknownFigures } from '../shared/figures';
import { slideText } from './review';
import { cut, fieldsOf, layoutNamed, settleSlide, textsOf } from './settle';

type Ask = (
  messages: ChatMessage[],
  signal: AbortSignal,
  purpose?: CompletionPurpose,
) => Promise<string>;

/**
 * Asks until `read` can use the answer; what was wrong with one goes back with the next try. What
 * `doubt` finds in a good one goes back once.
 */
async function usable<T>(
  ask: Ask,
  messages: ChatMessage[],
  signal: AbortSignal,
  read: (raw: string, last: boolean) => T,
  doubt: (value: T) => string | undefined,
): Promise<T> {
  let more: ChatMessage[] = [];
  let doubted: T | undefined;
  for (let tries = 0; ; tries++) {
    const raw = await ask([...messages, ...more], signal, 'presentation-deck');
    if (signal.aborted) throw new DOMException('Stopped', 'AbortError');
    let wrong: string | undefined;
    try {
      const value = read(raw, tries >= 2);
      wrong = doubted === undefined ? doubt(value) : undefined;
      if (!wrong) return value;
      doubted = value;
    } catch (error) {
      if (doubted !== undefined) return doubted;
      // What was wrong is for the model. The person can only try again.
      if (tries >= 2)
        throw new Error(
          t(
            '模型没有给出可用的演示稿。请重试，或换一个模型。',
            'The model gave no deck that can be used. Try again, or choose another model.',
          ),
        );
      wrong = (error as Error).message;
    }
    more = [
      ...more,
      { role: 'assistant', content: raw },
      { role: 'user', content: `${wrong}\nAnswer again with the whole JSON.` },
    ];
  }
}

/** What the person asked for, and what the model made of it. */
export const taskOf = (words: string, brief: string) =>
  words.trim() === brief.trim() ? brief : `${words}\n\n${brief}`.slice(0, 6000);

/** The open presentation as a source, for a deck that is made from it. */
export function asMaterial({ snapshot, details, known }: DeckRead): Material | undefined {
  const { source, slides } = contentsOf(snapshot, details);
  if (!source.text) return undefined;
  const charts = snapshot.slides.flatMap(({ id, index }): MaterialTable[] => {
    const chart = known?.get(id)?.chart;
    if (!chart) return [];
    const [headers, ...rows] = chart.rows;
    return [
      {
        id: `${SLIDES_SOURCE}-chart-${index + 1}`,
        name: snapshot.slides[index]?.title ?? '',
        headers: headers.map((one, i) => String(one || (i ? i : '-'))),
        rows,
      },
    ];
  });
  return {
    ...source,
    name: t('打开的演示稿', 'The open presentation'),
    text: slides
      .map(({ number, title, objects }) =>
        [
          `${number}. ${title}`,
          ...objects.map(({ text }) => text).filter((one) => one !== title),
        ].join('\n'),
      )
      .join('\n\n')
      .slice(0, MOST_WORDS),
    tables: [...source.tables, ...charts],
  };
}
/** As much of the open presentation as goes along. */
const MOST_WORDS = 40_000;

/** What a plan or a deck may name: files, tables and pictures. */
function knownIn({ materials }: MaterialContext, brought?: unknown) {
  const ids = new Set(materials.map(({ id }) => id));
  const tables = new Set(materials.flatMap(({ tables: own }) => own.map(({ id }) => id)));
  for (const one of Array.isArray(brought) ? brought : []) tables.add(String(fieldsOf(one).id));
  return {
    sources: (some: unknown) => textsOf(some).filter((id) => ids.has(id)),
    table: (id: unknown) => tables.has(String(id)),
    image: (id: unknown) => materials.some((one) => one.id === id && one.image),
  };
}

/** A plan as the model wrote it, without what it would be refused for: its form is ours to mend. */
function plannedIn(raw: string, context: MaterialContext, pages: number): DeckPlan {
  const data = readObject(raw);
  if (!Array.isArray(data?.slides))
    throw new Error(
      `This isn’t a plan. Give {"title":"…","slides":[{"title":"…","layout":"…","points":["…"],"sources":[]}]} with ${pages} slide${pages === 1 ? '' : 's'}, not the request again.`,
    );
  const known = knownIn(context, data.tables);
  const slides = data.slides.map((one) => {
    const { title, layout, points, bullets, subtitle, tableId, imageId, sources } = fieldsOf(one);
    const said = textsOf(points ?? bullets ?? subtitle).map(
      (point) => cut(point, PLAN_LIMITS.point)[0],
    );
    const named = layoutNamed(layout);
    // Without its data, a chart, a table or a picture is what is said about it.
    const lacks =
      named === undefined ||
      named === 'dashboard' ||
      ((named === 'chart' || named === 'table') && !known.table(tableId)) ||
      (named === 'image' && !known.image(imageId));
    return {
      title: cut(String(title ?? ''), PLAN_LIMITS.title)[0],
      layout: lacks ? (said.length ? 'bullets' : 'statement') : named,
      points: said.slice(0, PLAN_LIMITS.points),
      ...(known.table(tableId) && { tableId }),
      ...(known.image(imageId) && { imageId }),
      sources: known.sources(sources),
    };
  });
  const title = cut(String(data.title ?? '-'), PLAN_LIMITS.deckTitle)[0];
  const { tables } = data;
  return parsePlan(
    JSON.stringify({ title, slides, ...(tables ? { tables } : {}) }),
    context,
    pages,
  );
}

/** A slide of a plan as it is, when nothing better came of it. */
function fromPlan({ title, points, layout }: PlanSlide): Record<string, unknown> {
  if (['cover', 'closing', 'section'].includes(layout)) return { title, layout };
  return points.length
    ? { title, layout: 'bullets', bullets: points }
    : { title, layout: 'statement' };
}

/**
 * The slides of a deck as the model wrote them, each with the layout that shows what it holds.
 * Nobody has seen the plan, so nothing hangs on its layouts; but a slide that is left empty gets
 * its points, and on the `last` try so does one that can't be used.
 */
function writtenIn(
  raw: string,
  context: MaterialContext,
  plan: DeckPlan,
  last: boolean,
): DeckSlide[] {
  const data = readObject(raw);
  const written = Array.isArray(data?.slides) ? data.slides : [];
  if (written.length !== plan.slides.length && !last)
    throw new Error(`The deck has to have ${plan.slides.length} slides, not ${written.length}.`);
  const known = knownIn(context);
  const parse = (one: object) =>
    parseDeck(JSON.stringify({ title: '-', slides: [one] }), context, undefined, true).slides[0];
  return plan.slides.map((planned, i) => {
    const { chart, tableId, imageId, sources, ...rest } = fieldsOf(written[i]);
    const own = fieldsOf(chart).tableId;
    const { slide, left } = settleSlide({
      ...rest,
      ...(chart !== undefined && (!own || known.table(own)) && { chart }),
      ...(known.table(tableId) && { tableId }),
      ...(known.image(imageId) && { imageId }),
    });
    const empty = Object.keys(slide).every((key) => ['title', 'layout', 'notes'].includes(key));
    const spec = {
      ...(empty && planned.points.length
        ? { ...fromPlan(planned), ...(slide.notes ? { notes: slide.notes } : {}) }
        : slide),
      sources: known.sources(sources),
    };
    try {
      const made = parse(spec);
      return { ...made, notes: [made.notes, ...left].filter(Boolean).join('\n').slice(0, 2500) };
    } catch (error) {
      if (last) return parse(fromPlan(planned));
      const why = (error as Error).message.replace(/第 \d+ 页|Slide \d+/g, t('这一页', 'it'));
      throw new Error(`Slide ${i + 1}, “${planned.title}”: ${why}`);
    }
  });
}

/** A presentation with one slide that nobody has written on, as PowerPoint starts with. */
export function isBlank({ snapshot: { slides } }: DeckRead): boolean {
  return (
    slides.length === 1 &&
    slides[0].shapes.every(({ text, type }) => !text?.trim() && /placeholder|^14$|text/i.test(type))
  );
}

/**
 * Plans a deck from a brief and writes it, without asking anybody. It goes after the slides
 * there are, in their look, and takes the place of the empty slide of a new presentation.
 */
export async function buildDeck(
  { pages, brief, words }: { pages: number; brief: string; words: string },
  read: DeckRead,
  {
    context: given,
    ask,
    signal,
    progress,
    canRemove,
  }: {
    context: MaterialContext;
    ask: Ask;
    signal: AbortSignal;
    progress: (step: 'planning' | 'building') => void;
    canRemove: boolean;
  },
): Promise<DeckChange[]> {
  const { slides } = read.snapshot;
  // The model that writes the deck sees the open one, too: what it isn't told, it makes up.
  const open = asMaterial(read);
  const context = open ? { ...given, materials: [open, ...given.materials] } : given;
  const task = taskOf(words, brief);
  const known = [
    task,
    ...slides.map(slideText),
    ...partsOf([...given.materials, ...(open ? [{ ...open, text: '' }] : [])]),
  ];
  const doubt = (said: string, data = '') => {
    const unknown = [...unknownFigures(data, known, 'data'), ...unknownFigures(said, known)];
    return unknown.length
      ? `These figures are in none of the materials: ${[...new Set(unknown)].join(', ')}. Take them out or use the right ones.`
      : undefined;
  };
  progress('planning');
  const plan = await usable(
    ask,
    planMessages(context, task, pages),
    signal,
    (raw) => plannedIn(raw, context, pages),
    (one) => doubt(one.slides.flatMap(({ title, points }) => [title, ...points]).join('\n')),
  );
  progress('building');
  const sources = planContext(plan, context);
  const theme = lookAt(read, slides.length - 1);
  const written = await usable(
    ask,
    planDeckMessages(context, task, plan),
    signal,
    (raw, final) => writtenIn(raw, sources, plan, final),
    (one) => doubt(wordsOf({ slides: one, context: sources, theme })),
  );
  const last = slides[slides.length - 1];
  const blank = isBlank(read);
  return [
    {
      id: 'deck',
      kind: 'add',
      ...(last && { afterId: last.id }),
      made: {
        // The open presentation isn't a source to name on a slide that goes into it.
        slides: written.map((slide) => ({
          ...slide,
          sources: slide.sources.filter((id) => id !== SLIDES_SOURCE),
        })),
        context: sources,
        theme,
      },
    },
    ...(blank && canRemove ? [{ id: 'blank', kind: 'delete' as const, slideIds: [last.id] }] : []),
  ];
}
