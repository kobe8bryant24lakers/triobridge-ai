// How new paragraphs look: like those of their kind that are there, and otherwise as Word has it.
import type { Block } from '../../document/blocks';
import { isBody, typedHeadings, typedNumber } from '../../document/noticed';
import {
  STYLE_KEYS,
  type Look,
  type NewParagraph,
  type Paragraph,
  type Part,
  type StyleKey,
  type StyleName,
} from '../../document/types';
import { refuse, type Draft } from './desk';

/** Other names of Word's styles, in English and Chinese. */
const NAMES: Record<string, StyleKey> = {
  ...{
    body: 'normal',
    'body text': 'normal',
    text: 'normal',
    paragraph: 'normal',
    default: 'normal',
  },
  ...{ 正文: 'normal', 标题: 'title', 文档标题: 'title', 副标题: 'subtitle', 引用: 'quote' },
  ...{ 'block quote': 'quote', 'intense quote': 'quote', 题注: 'caption', heading: 'heading 1' },
  ...{ bullet: 'list bullet', bullets: 'list bullet', 列表项目符号: 'list bullet' },
  ...{ 项目符号: 'list bullet', number: 'list number', numbers: 'list number' },
  ...{ 列表编号: 'list number', 编号: 'list number' },
};
/** A style by any of its names, or one of the document's own. */
export function styleNamed(name: string, { paragraphs }: Draft): StyleName {
  const own = name
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, ' ');
  const there = paragraphs.find(({ style }) => style.toLowerCase() === own);
  const { key } = there ?? {};
  if (there) return key && key !== 'contents' ? { key } : { name: there.style };
  const [, level] = /^(?:heading|h|标题|header)\s?([1-9])$/.exec(own) ?? [];
  if (level) return { key: `heading ${level}` as StyleKey };
  if ((STYLE_KEYS as readonly string[]).includes(own)) return { key: own as StyleKey };
  if (NAMES[own]) return { key: NAMES[own] };
  const others = [...new Set(paragraphs.flatMap((one) => (one.key ? [] : [one.style])))];
  return refuse(
    `there is no style “${name}”. There are ${['Normal, Title, Subtitle, Heading 1 to 9, Quote, Caption, List Bullet, List Number', ...others].join(', ')}`,
  );
}
const styleOf = ({ key, style }: Paragraph): StyleName =>
  key && key !== 'contents' ? { key } : { name: style };

/** What of a paragraph's look a new one gets: not that some of its words, or all, stand out. */
function common(
  { bold, italic: _, underline: __, strike: ___, highlight: ____, ...look }: Look,
  keepBold = false,
): Look {
  return keepBold && bold ? { ...look, bold } : look;
}
/** A paragraph with other words that looks like one that is there. */
export function likeParagraph(draft: Draft, at: number, parts: Part[]): NewParagraph {
  const one = draft.paragraphs[at - 1];
  const { item, look } = one;
  const isHeading = Boolean(one.level) || typedHeadings(draft.paragraphs).includes(at);
  return {
    ...{ parts, style: styleOf(one), look: common(look, isHeading) },
    ...(item && { item: { depth: item.depth, ordered: item.ordered } }),
  };
}

/** The one of its kind that is nearest to a place, before it if there is one. */
function nearest(
  paragraphs: Paragraph[],
  at: number,
  fits: (one: Paragraph, at: number) => unknown,
): number | undefined {
  for (let i = at; i > 0; i--) if (fits(paragraphs[i - 1], i)) return i;
  for (let i = at + 1; i <= paragraphs.length; i++) if (fits(paragraphs[i - 1], i)) return i;
  return undefined;
}
/** Text that isn't only a short line, or any if there is no other. */
const MOST_OF_A_LINE = 40;

/** A block of new text as a paragraph for this place. */
export function styled(
  draft: Draft,
  block: Extract<Block, { kind: 'paragraph' }>,
  at: number,
): NewParagraph {
  const { paragraphs } = draft;
  const { role, level, item, parts } = block;
  const like = (own: number | undefined, otherwise: NewParagraph): NewParagraph =>
    own ? { ...likeParagraph(draft, own, parts), ...(item && { item }) } : otherwise;
  if (role === 'heading') {
    const key: StyleKey = `heading ${level!}` as StyleKey;
    const own = nearest(paragraphs, at, (one) => one.level === level);
    if (own) return numbered(draft, like(own, { parts, style: { key } }), level!, at);
    // Where headings are only bold text, a new one is, too.
    const typed = paragraphs.some((one) => one.level) ? [] : typedHeadings(paragraphs);
    return like(
      nearest(paragraphs, at, (_, i) => typed.includes(i)),
      { parts, style: { key } },
    );
  }
  if (role === 'quote')
    return like(
      nearest(paragraphs, at, ({ key }) => key === 'quote'),
      { parts, style: { key: 'quote' } },
    );
  // A line with a number like those of the headings is one, however they are made.
  const words = parts.map((part) => part.text).join('');
  const kind = role === 'body' && words.length <= 40 ? typedNumber(words)?.kind : undefined;
  if (kind) {
    const typed = typedHeadings(paragraphs);
    const heading = nearest(
      paragraphs,
      at,
      (one, i) => (one.level || typed.includes(i)) && typedNumber(one.text)?.kind === kind,
    );
    if (heading) return like(heading, { parts, style: { key: 'normal' } });
  }
  const text = (one: Paragraph) => isBody(one) && !one.look.bold;
  const body =
    nearest(paragraphs, at, (one) => text(one) && one.text.length >= MOST_OF_A_LINE) ??
    nearest(paragraphs, at, text);
  if (role === 'item') {
    const own = nearest(
      paragraphs,
      at,
      (one) => one.item?.ordered === item!.ordered && one.item.depth === item!.depth && !one.cell,
    );
    if (own) return like(own, { parts, style: { key: 'normal' } });
    const { font, size, color } = body ? paragraphs[body - 1].look : {};
    // As Word's own buttons make it. The styles for lists have no levels, and count on from one list
    // to the next.
    return {
      ...{ parts, item: item!, style: { key: 'normal' } },
      look: { ...(font && { font }), ...(size && { size }), ...(color && { color }) },
    };
  }
  return like(body, { parts, style: { key: 'normal' } });
}
/**
 * A heading among others with typed numbers gets one as well. What it has to be is seen later. One
 * before the first of them, such as a summary, has none.
 */
function numbered(draft: Draft, one: NewParagraph, level: number, at: number): NewParagraph {
  const text = one.parts.map((part) => part.text).join('');
  if (typedNumber(text)) return one;
  const { paragraphs } = draft;
  const siblings = paragraphs.flatMap((own, i) => (own.level === level ? [i + 1] : []));
  const numbers = siblings.filter((own) => typedNumber(paragraphs[own - 1].text));
  if (numbers.length < 2 || numbers.length * 2 < siblings.length) return one;
  const own = numbers.filter((other) => other <= at).pop();
  if (!own) return one;
  const typed = typedNumber(paragraphs[own - 1].text)!;
  const [, space = ''] = /^(\s*)/.exec(paragraphs[own - 1].text.slice(typed.length)) ?? [];
  const parts = [...typed.parts.slice(0, -1), typed.parts[typed.parts.length - 1] + 1];
  return { ...one, parts: [{ text: typed.as(parts) + space }, ...one.parts] };
}
