// How paragraphs and words look: styles, lists and formats.
import { commonLook, kindOf } from '../../document/noticed';
import {
  HIGHLIGHTS,
  PARAGRAPH_LOOKS,
  type Highlight,
  type Look,
  type Step,
} from '../../document/types';
import { colorOf } from '../shared/colors';
import {
  outside,
  paragraphIn,
  paragraphsIn,
  refuse,
  same,
  textIn,
  type Change,
  type Desk,
  type Fields,
} from './desk';
import { listed, whereIn } from './ops-words';
import { styleNamed } from './styles';

const pick = (look: Look, keys: readonly string[]): Look =>
  Object.fromEntries(Object.entries(look).filter(([key]) => keys.includes(key)));
const differs = (now: Look, wanted: Look): Look =>
  Object.fromEntries(
    Object.entries(wanted).filter(([key, value]) => now[key as keyof Look] !== value),
  );

/** A style for paragraphs. */
export function style(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const name =
    textIn(one.style ?? one.name) ?? refuse('say which style, such as "style":"Heading 2"');
  const own = styleNamed(name, draft);
  const places = paragraphsIn(one.p, desk) ?? refuse('say which paragraphs, such as "p":[3,12]');
  const allowed = places.filter((at) => draft.touches(at) && draft.paragraphs[at - 1].text.trim());
  if (!allowed.length) outside();
  const steps: Step[] = [];
  const ids: string[] = [];
  for (const at of allowed) {
    const { text: was, key, style: before } = draft.paragraphs[at - 1];
    if ('key' in own ? key === own.key : before === own.name) continue;
    steps.push(...draft.make({ do: 'dress', at, was, style: own }));
    ids.push(draft.ids[at - 1]);
  }
  return steps.length ? { kind: 'dress', style: own, ids, texts: [], steps } : same();
}

const LISTS: Record<string, 'bullets' | 'numbers' | 'none'> = {
  ...{
    bullet: 'bullets',
    bullets: 'bullets',
    bulleted: 'bullets',
    unordered: 'bullets',
    项目符号: 'bullets',
  },
  ...{
    number: 'numbers',
    numbers: 'numbers',
    numbered: 'numbers',
    ordered: 'numbers',
    编号: 'numbers',
  },
  ...{ none: 'none', off: 'none', text: 'none', 无: 'none' },
};
export function list(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const kind = LISTS[String(one.kind ?? one.list ?? one.type ?? 'bullets').toLowerCase()];
  if (!kind) refuse('kind is bullets, numbers or none');
  const places = paragraphsIn(one.p, desk) ?? refuse('say which paragraphs, such as "p":"5-9"');
  const allowed = places.filter((at) => draft.touches(at) && draft.paragraphs[at - 1].text.trim());
  if (!allowed.length) outside();
  const depth = Math.min(8, Math.max(0, Math.round(Number(one.level ?? 1)) - 1 || 0));
  return listed(desk, allowed, kind, depth);
}

const ALIGNS: Record<string, NonNullable<Look['align']>> = {
  ...{ left: 'left', center: 'center', centre: 'center', centered: 'center', centred: 'center' },
  ...{ right: 'right', justify: 'justify', justified: 'justify', both: 'justify' },
  ...{ 左对齐: 'left', 居中: 'center', 右对齐: 'right', 两端对齐: 'justify' },
};
const LIGHTS: Record<string, Highlight> = {
  ...{ grey: 'gray', cyan: 'turquoise', magenta: 'pink', off: 'none', false: 'none', no: 'none' },
  ...{
    黄色: 'yellow',
    绿色: 'green',
    红色: 'red',
    蓝色: 'blue',
    粉色: 'pink',
    灰色: 'gray',
    无: 'none',
  },
};
/** What an operation says of a look. */
function lookIn(one: Fields): Look {
  const look: Look = {};
  for (const key of ['bold', 'italic', 'underline', 'strike'] as const)
    if (one[key] !== undefined && one[key] !== null)
      look[key] = one[key] === true || /^(?:true|yes|on)$/i.test(String(one[key]));
  if (one.color !== undefined && one.color !== null) {
    const given = String(one.color);
    look.color =
      colorOf(given) ??
      (/^(?:auto|automatic|default|none)$/i.test(given)
        ? '#000000'
        : refuse(`“${given}” is no color. Give one such as "#C00000"`));
  }
  if (one.highlight !== undefined && one.highlight !== null) {
    const given = String(one.highlight).toLowerCase();
    const own = LIGHTS[given] ?? (given === 'true' ? 'yellow' : given);
    if (!(HIGHLIGHTS as readonly string[]).includes(own))
      refuse(`highlight is one of ${HIGHLIGHTS.join(', ')}`);
    look.highlight = own as Highlight;
  }
  const number = (value: unknown, name: string, least: number, most: number) => {
    const own = parseFloat(String(value));
    return own >= least && own <= most
      ? Math.round(own * 100) / 100
      : refuse(`${name} is a number from ${least} to ${most}`);
  };
  if (one.size !== undefined && one.size !== null) look.size = number(one.size, 'size', 4, 200);
  if (one.font) look.font = String(one.font).trim().slice(0, 60);
  if (one.align)
    look.align =
      ALIGNS[String(one.align).toLowerCase()] ?? refuse('align is left, center, right or justify');
  const { before, after, line, spacing, left, indent, first } = one;
  if (before !== undefined && before !== null) look.before = number(before, 'before', 0, 200);
  if (after !== undefined && after !== null) look.after = number(after, 'after', 0, 200);
  if ((line ?? spacing) !== undefined) look.line = number(line ?? spacing, 'line', 0.5, 5);
  if ((left ?? indent) !== undefined) look.left = number(left ?? indent, 'left', 0, 500);
  if (first !== undefined && first !== null) look.first = number(first, 'first', -200, 200);
  return look;
}
/** What of a paragraph's look another one can have. */
const ALIKE = [
  'font',
  'size',
  'color',
  'bold',
  'italic',
  'underline',
  'align',
  'before',
  'after',
  'line',
  'left',
  'first',
];

/** The look of paragraphs, or of some words wherever they are. */
export function format(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const { paragraphs } = draft;
  const words = textIn(one.on ?? one.words ?? one.find);
  const isAlike = one.like !== undefined || one.clear === true;
  if (isAlike) return alike(desk, one);
  const look = lookIn(one);
  if (!Object.keys(look).length) refuse('say how it is to look, such as "bold":true');
  const named = paragraphsIn(one.p, desk);
  if (words === undefined && !named) refuse('say which paragraphs with p, or which words with on');
  const places = (named ?? paragraphs.map((_, i) => i + 1)).filter(
    (at) => paragraphs[at - 1].key !== 'contents',
  );
  const steps: Step[] = [];
  const ids: string[] = [];
  let count = 0;
  let beyond = false;
  for (const at of places) {
    const { text: was, look: now } = paragraphs[at - 1];
    if (!was.trim()) continue;
    const letters = Object.fromEntries(
      Object.entries(look).filter(([key]) => !(PARAGRAPH_LOOKS as readonly string[]).includes(key)),
    ) as Look;
    const part = words === undefined ? draft.partOf(at) : undefined;
    const parts = words === undefined ? (part ? [part] : []) : whereIn(was, words);
    if (words !== undefined ? !parts.length : false) continue;
    const allowed = parts.filter(({ from, to }) => draft.allows(at, from, to));
    if (words !== undefined ? !allowed.length : !draft.touches(at)) {
      beyond = true;
      continue;
    }
    const own: Step[] = [];
    for (const { from, to } of allowed)
      if (Object.keys(differs(now, letters)).length)
        own.push({ do: 'dress', at, was, part: { from, to }, look: letters });
    // What only a paragraph can have, it gets as a whole.
    const whole = differs(now, allowed.length ? pick(look, PARAGRAPH_LOOKS) : look);
    if (Object.keys(whole).length) own.push({ do: 'dress', at, was, look: whole });
    if (!own.length) continue;
    count += allowed.length;
    steps.push(...draft.make(...own));
    ids.push(draft.ids[at - 1]);
  }
  if (!steps.length) {
    if (words !== undefined && !places.some((at) => whereIn(paragraphs[at - 1].text, words).length))
      refuse(`“${words}” is ${named ? 'in none of these paragraphs' : 'nowhere in the document'}`);
    if (beyond) outside();
    same();
  }
  return {
    kind: 'dress',
    look,
    ids,
    texts: [],
    steps,
    ...(words !== undefined && { words, count }),
  };
}
/** The look of another paragraph, or that of most of their kind. */
function alike(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const { paragraphs } = draft;
  const isMost =
    one.clear === true || /^(?:most|others|same|the others|大多数|其他)$/i.test(String(one.like));
  const source = isMost ? undefined : paragraphs[paragraphIn(one.like, desk) - 1];
  const places = (paragraphsIn(one.p, desk) ?? paragraphs.map((_, i) => i + 1)).filter((at) =>
    draft.touches(at),
  );
  if (!places.length) outside();
  const steps: Step[] = [];
  const ids: string[] = [];
  for (const at of places) {
    const { text: was, look: now, style: name } = paragraphs[at - 1];
    if (!was.trim()) continue;
    if (source && source.style !== name) {
      const { key, style: own } = source;
      steps.push(
        ...draft.make({
          do: 'dress',
          at,
          was,
          style: key && key !== 'contents' ? { key } : { name: own },
        }),
      );
    }
    const kind = kindOf(paragraphs[at - 1]);
    const wanted = source ? pick(source.look, ALIKE) : kind ? commonLook(paragraphs, kind) : {};
    const look = differs(
      source && source.style !== name ? draft.paragraphs[at - 1].look : now,
      wanted,
    );
    if (Object.keys(look).length) steps.push(...draft.make({ do: 'dress', at, was, look }));
    if (steps.some((step) => step.do === 'dress' && step.at === at)) ids.push(draft.ids[at - 1]);
  }
  if (!steps.length) same();
  const like = source ? draft.ids[paragraphs.indexOf(source)] : 'most';
  return { kind: 'dress', like, ids, texts: [], steps };
}
