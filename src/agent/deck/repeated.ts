import type { PresentationSnapshot, ShapeState, SlideState } from '../../presentation/types';

// Texts that were put on many slides here: the number of each, and what else is on all of them.
// They belong to the deck, not to what a slide says. When slides come, go or move, the numbers
// are put right, and new slides get theirs.

/** Whether an object is a text box that was put on a slide in a conversation. */
export const isPlaced = ({ name }: Pick<ShapeState, 'name'>) =>
  /^TrioBridge [a-z0-9]{1,8}$/.test(name);

/** A name for one, which no other has. */
export const newName = () => `TrioBridge ${Math.random().toString(36).slice(2, 10)}`;

export interface Repeated {
  /** The text, with {page} and {pages} for the numbers. */
  template: string;
  /** Where it is. */
  on: { slideId: string; shapeId: string }[];
  /** On more than half of the slides: new ones get it too. */
  most: boolean;
}

/** The first place where a number stands by itself becomes a name. */
function named(text: string, number: number, name: string): string {
  const digits = String(number);
  for (let at = text.indexOf(digits); at >= 0; at = text.indexOf(digits, at + 1)) {
    const end = at + digits.length;
    if (!/\d/.test((text[at - 1] ?? '') + (text[end] ?? '')))
      return `${text.slice(0, at)}{${name}}${text.slice(end)}`;
  }
  return text;
}
/** The text of a slide's number, as it was given. Other texts stay as they are. */
function templateOf(text: string, page: number, pages: number): string {
  const numbered = named(text, page, 'page');
  return numbered === text ? text : named(numbered, pages, 'pages');
}
/** A template on a slide. */
export const filledIn = (template: string, page: number, pages: number): string =>
  template.replace(/\{page\}/g, String(page)).replace(/\{pages\}/g, String(pages));

/** Whether a text that is on so many slides is on more than half of them. */
export const onMost = (count: number, slides: number) => count > slides / 2;
/**
 * The texts that were put on more than half of the slides, at the same place on each, and the
 * numbers of slides also where only some have one.
 */
export function repeatedTexts({ slides }: PresentationSnapshot): Repeated[] {
  const found = new Map<string, Omit<Repeated, 'most'> & { at: ShapeState }>();
  for (const { id: slideId, index, shapes } of slides)
    for (const shape of shapes) {
      if (!isPlaced(shape) || !shape.text?.trim()) continue;
      const template = templateOf(shape.text, index + 1, slides.length);
      const same = [...found.values()].find(
        ({ template: other, at }) =>
          other === template &&
          // The number of a slide is one wherever it is.
          (template.includes('{page}') || Math.abs(at.top - shape.top) < 12),
      );
      if (same) same.on.push({ slideId, shapeId: shape.id });
      else
        found.set(`${slideId}/${shape.id}`, {
          template,
          on: [{ slideId, shapeId: shape.id }],
          at: shape,
        });
    }
  return [...found.values()]
    .map(({ template, on }) => ({ template, on, most: onMost(on.length, slides.length) }))
    .filter(({ template, on, most }) => on.length > 1 && (most || template.includes('{page}')));
}
/** Texts that are a template on some slide, whatever numbers they hold. */
export function likeTemplate(template: string): RegExp {
  const parts = template
    .split(/(\{pages?\})/)
    .map((part) => (part[0] === '{' ? '\\d+' : part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  return new RegExp(`^${parts.join('')}$`);
}
/** The numbers that were put on slides, by slide, also where they are wrong by now. */
export function pageNumbers(deck: PresentationSnapshot): Map<string, ShapeState> {
  const like = repeatedTexts(deck)
    .filter(({ template }) => template.includes('{page}'))
    .map(({ template }) => likeTemplate(template));
  const found = new Map<string, ShapeState>();
  for (const { id, shapes } of like.length ? deck.slides : []) {
    const own = shapes.find(
      (shape) => isPlaced(shape) && like.some((one) => one.test(shape.text ?? '')),
    );
    if (own) found.set(id, own);
  }
  return found;
}
/** The number of one slide as it is on another one. Nothing where it isn't the slide's number. */
export function numberFor(text: string, from: number, to: number, slides: number) {
  const template = templateOf(text, from, slides);
  return template.includes('{page}') ? filledIn(template, to, slides) : undefined;
}
/** The number on a slide: one that was put there here, or PowerPoint's own. */
export const numberOf = (
  { id, shapes }: SlideState,
  numbers: Map<string, ShapeState>,
): ShapeState | undefined =>
  numbers.get(id) ??
  shapes.find(
    ({ role, name }) =>
      role === 'footer' && /(?:slide|page) number|(?:幻灯片|灯片)?编号|页码/i.test(name),
  );
/** What an operation may call the number of a slide, instead of naming an object. */
export const isNumberName = (name: unknown): boolean =>
  /^#?(?:(?:the\s+)?(?:page|slide)?[\s_-]*(?:number|no\.?)s?|页码|页号|编号|\{page\})$/i.test(
    String(name ?? '').trim(),
  );
const NUMBERING =
  /^(?:page|slide|no\.?|p\.?|第|#|[-–—|·\s])*\{page\}\s*(?:页|頁)?\s*(?:[,，]?\s*(?:of|[/／|]|共)\s*(?:\d+|\{pages\})\s*(?:页|頁|pages?|slides?)?)?[-–—|·\s]*$/i;
/** Whether `form` is the number of a slide in another form: “2 of 9” or “第 2 页” for 2. */
export const isNumbering = (number: string, form: string): boolean =>
  NUMBERING.test(named(form, Number(number), 'page'));
/** The same as keys, slide/object. */
export const repeatedKeys = (deck: PresentationSnapshot): Set<string> =>
  new Set(
    repeatedTexts(deck).flatMap(({ on }) =>
      on.map(({ slideId, shapeId }) => `${slideId}/${shapeId}`),
    ),
  );
