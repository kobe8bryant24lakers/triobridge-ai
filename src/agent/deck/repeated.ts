import type { PresentationSnapshot, ShapeState } from '../../presentation/types';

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

/** Whether a text with these places is on more than half of the slides. */
export const onMost = (on: Repeated['on'], slides: number) => on.length > slides / 2;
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
        ({ template: other, at }) => other === template && Math.abs(at.top - shape.top) < 12,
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
    .map(({ template, on }) => ({ template, on, most: onMost(on, slides.length) }))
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
/** The same as keys, slide/object. */
export const repeatedKeys = (deck: PresentationSnapshot): Set<string> =>
  new Set(
    repeatedTexts(deck).flatMap(({ on }) =>
      on.map(({ slideId, shapeId }) => `${slideId}/${shapeId}`),
    ),
  );
