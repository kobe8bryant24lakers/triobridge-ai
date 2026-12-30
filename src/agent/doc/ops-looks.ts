// How paragraphs and words look: styles, lists and formats.
import { commonLook, kindOf, levelsOf, typedNumber } from '../../document/noticed';
import {
  HIGHLIGHTS,
  PARAGRAPH_LOOKS,
  type Highlight,
  type Look,
  type Step,
} from '../../document/types';
import { colorOf } from '../shared/colors';
import {
  everyIn,
  everyNamed,
  isOfMoney,
  matchesIn,
  patternIn,
  type Every,
} from '../../document/kinds';
import {
  fieldsOf,
  outside,
  Refusal,
  paragraphIn,
  paragraphsIn,
  refuse,
  same,
  tableIn,
  textIn,
  type Change,
  type Desk,
  type Fields,
} from './desk';
import { columnIn, rowIn } from './ops-tables';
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
  const [only, ...others] = allowed;
  const isAlone = !others.length && ![only - 2, only].some((i) => draft.paragraphs[i]?.item);
  // “Languages: English. Tools: Excel. Other: first aid.”
  const parts = draft.paragraphs[only - 1].text.split(/[.;。；]\s*(?=\S)/).length;
  if (kind !== 'none' && isAlone && parts > 1 && !draft.paragraphs[only - 1].item)
    refuse(
      'one paragraph makes one item. To make a list of what is in it give rewrite with a line for each: "- first\\n- second"',
    );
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

/** The cells of a table that an operation names by row and column, or all of them. */
function cellsOf(one: Fields, desk: Desk): number[] | undefined {
  if (one.table === undefined && one.row === undefined && one.column === undefined)
    return undefined;
  const table = tableIn(one.table, desk);
  const row = one.row === undefined ? undefined : rowIn(one.row, table, desk);
  const column = one.column === undefined ? undefined : columnIn(one.column, table, desk);
  return desk.draft.paragraphs.flatMap(({ cell }, i) =>
    cell?.table === table.now &&
    cell.row === (row ?? cell.row) &&
    cell.column === (column ?? cell.column)
      ? [i + 1]
      : [],
  );
}
const MANY: Record<Every, string> = {
  ...{ amount: 'amount of money', date: 'date', percentage: 'percentage', number: 'number' },
};
/** What a pattern found: the pattern itself says nothing to a reader. */
function someOf(found: string[]): string {
  const all = [...new Set(found)];
  return all.slice(0, 3).join(', ') + (all.length > 3 ? '…' : '');
}
/** Finds what an operation is about within a paragraph; nothing where that is all of it. */
function seeking(one: Fields, desk: Desk) {
  const { paragraphs } = desk.draft;
  const given = [one.on ?? one.words ?? one.find ?? []].flat().map(String);
  const every =
    one.every === undefined || one.every === null
      ? undefined
      : (everyNamed(String(one.every)) ??
        refuse('every is one of amount, date, percentage and number'));
  if (every)
    return {
      every,
      isPattern: false,
      name: MANY[every],
      find: (at: number) => {
        const { text, cell } = paragraphs[at - 1];
        if (every === 'amount' && cell && cell.row > 1) {
          const head = paragraphs.find(
            (own) =>
              own.cell?.table === cell.table &&
              own.cell.row === 1 &&
              own.cell.column === cell.column,
          );
          if (head && isOfMoney(head.text)) return everyIn(text, 'number');
        }
        return everyIn(text, every);
      },
    };
  if (!given.length) return undefined;
  const isThere = given.some((own) => paragraphs.some(({ text }) => whereIn(text, own).length));
  const [pattern] = isThere ? [] : given.flatMap((own) => patternIn(own) ?? []);
  const words = given.join(', ');
  return {
    words,
    isPattern: pattern !== undefined,
    name: `“${words}”`,
    find: (at: number) => {
      const { text } = paragraphs[at - 1];
      if (pattern) return matchesIn(text, pattern);
      const found = given.flatMap((own) => whereIn(text, own)).sort((a, b) => a.from - b.from);
      // One may be within another.
      return found.filter(({ from }, i) => !found.slice(0, i).some(({ to }) => from < to));
    },
  };
}

/**
 * Whether whole paragraphs are meant, though on says something: “all”, or, for a font and its
 * size, only the words that a paragraph begins with.
 */
function isForAll(one: Fields, look: Look, named: number[] | undefined, desk: Desk): boolean {
  const { paragraphs } = desk.draft;
  const given = [one.on ?? one.words ?? one.find ?? []].flat().map(String);
  if (!named?.length || given.length !== 1) return false;
  const places = named.map((at) => whereIn(paragraphs[at - 1].text, given[0]));
  const isWord =
    /^\s*(?:all|everything|whole|entire|the (?:whole|entire) paragraph|全部|整段|所有)\s*$/i;
  if (isWord.test(given[0])) return places.every((own) => !own.length);
  const isFont = look.font !== undefined || look.size !== undefined;
  return isFont && places.every(([first]) => first?.from === 0);
}
/** The look of paragraphs or words, or, with a set, of several cells. */
export function formats(desk: Desk, one: Fields): Change[] {
  const { set, ...others } = one;
  if (!Array.isArray(set)) return [format(desk, one)];
  const changes = set.flatMap((own) => {
    try {
      return [format(desk, { ...others, ...fieldsOf(own) })];
    } catch (error) {
      if (error instanceof Refusal && error.kind === 'same') return [];
      throw error;
    }
  });
  return changes.length ? changes : same();
}
/** The look of paragraphs, or of some words wherever they are. */
export function format(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const { paragraphs } = draft;
  const isAlike = one.like !== undefined || one.clear === true;
  if (isAlike) return alike(desk, one);
  const look = lookIn({ ...one, ...fieldsOf(one.format) });
  if (!Object.keys(look).length) refuse('say how it is to look, such as "bold":true');
  const named = cellsOf(one, desk) ?? paragraphsIn(one.p, desk);
  const sought = isForAll(one, look, named, desk) ? undefined : seeking(one, desk);
  const given = sought?.words;
  if (!sought && !named) refuse('say which paragraphs with p, or which words with on');
  const levels = levelsOf(paragraphs);
  // All the words of a paragraph are the paragraph.
  const isWhole =
    given !== undefined &&
    named?.every((at) => {
      const text = paragraphs[at - 1].text.trim();
      const [found] = whereIn(text, given.replace(/^\s*#{1,9}\s+/, '').trim());
      // The number of a heading belongs to it.
      const number = levels[at - 1] ? (typedNumber(text)?.length ?? 0) : 0;
      const start = text.slice(number).length - text.slice(number).trimStart().length + number;
      return found?.to === text.length && (found.from === 0 || found.from === start);
    });
  const parted = isWhole ? undefined : sought;
  const all = paragraphs.flatMap(({ key }, i) => (key === 'contents' ? [] : [i + 1]));
  let places = named?.filter((at) => all.includes(at)) ?? all;
  if (parted && named && !places.some((at) => parted.find(at).length)) {
    // The number may be wrong where the words are right.
    const others = all.filter((at) => parted.find(at).length);
    if (others.length === 1 && draft.touches(others[0])) places = others;
    else if (others.length && !parted.every)
      refuse(
        `${parted.name} is in none of these paragraphs. It is in ${others
          .slice(0, 8)
          .map((at) => draft.shown(at))
          .join(', ')}`,
      );
  }
  const isHead = (at: number) => levels[at - 1] > 0 || /title/.test(paragraphs[at - 1].key ?? '');
  // Text that gets another size takes the headings between it along, but not to the same size.
  const isMixed =
    !parted && places.some(isHead) && places.some((at) => !isHead(at) && paragraphs[at - 1].text);
  const steps: Step[] = [];
  const ids: string[] = [];
  let count = 0;
  let beyond = false;
  const found: string[] = [];
  for (const at of places) {
    const { text: was, look: now } = paragraphs[at - 1];
    if (!was.trim()) continue;
    const { size, ...others } = look;
    const own = isMixed && isHead(at) ? others : { ...others, ...(size && { size }) };
    const letters = Object.fromEntries(
      Object.entries(own).filter(([key]) => !(PARAGRAPH_LOOKS as readonly string[]).includes(key)),
    ) as Look;
    const part = parted ? undefined : draft.partOf(at);
    const parts = parted ? parted.find(at) : part ? [part] : [];
    if (parted && !parts.length) continue;
    const allowed = parts.filter(({ from, to }) => draft.allows(at, from, to));
    if (parted ? !allowed.length : !draft.touches(at)) {
      beyond = true;
      continue;
    }
    const some: Step[] = [];
    for (const { from, to } of allowed)
      if (Object.keys(differs(now, letters)).length)
        some.push({ do: 'dress', at, was, part: { from, to }, look: letters });
    // What only a paragraph can have, it gets as a whole.
    const whole = differs(now, allowed.length ? pick(own, PARAGRAPH_LOOKS) : own);
    if (Object.keys(whole).length) some.push({ do: 'dress', at, was, look: whole });
    if (!some.length) continue;
    count += allowed.length;
    found.push(...allowed.map(({ from, to }) => was.slice(from, to)));
    steps.push(...draft.make(...some));
    ids.push(draft.ids[at - 1]);
  }
  if (!steps.length) {
    if (parted && !places.some((at) => parted.find(at).length)) {
      const { name, every } = parted;
      if (every) refuse(`there is no ${name} in ${named ? 'these paragraphs' : 'the document'}`);
      refuse(`${name} is ${named ? 'in none of these paragraphs' : 'nowhere in the document'}`);
    }
    if (beyond) outside();
    same();
  }
  return {
    kind: 'dress',
    look,
    ids,
    texts: [],
    steps,
    ...(parted && {
      count,
      ...(parted.every
        ? { every: parted.every }
        : { words: parted.isPattern ? someOf(found) : given }),
    }),
  };
}
/** The look of another paragraph, or that of most of their kind. */
export function alike(desk: Desk, one: Fields): Change {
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
