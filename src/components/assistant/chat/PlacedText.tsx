import { useMemo } from 'react';
import { wordMarkdownHtml } from '../../../../offline/app/word-markdown.mjs';

/** Words of an answer that name a place in the file, and which one. */
export interface NamedPlace<Place> {
  /** Where they begin. */
  at: number;
  text: string;
  place: Place;
}
const escaped = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** An answer in which the places it names can be pressed. Those in formulas and code are left alone. */
function withPlaces<Place>(
  html: string,
  placesIn: (words: string) => NamedPlace<Place>[],
  title: string,
): [string, Place[]] {
  const page = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const places: Place[] = [];
  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const words = node.textContent ?? '';
      const found = placesIn(words);
      if (!found.length) return;
      const parts = page.createDocumentFragment();
      let from = 0;
      for (const { at, text, place } of found) {
        parts.append(words.slice(from, at));
        const button = page.createElement('button');
        button.type = 'button';
        button.className = 'chat-answer__cell';
        button.title = title;
        button.dataset.place = String(places.push(place) - 1);
        button.textContent = text;
        parts.append(button);
        from = at + text.length;
      }
      parts.append(words.slice(from));
      node.parentNode!.replaceChild(parts, node);
      return;
    }
    if (/^(?:CODE|PRE|A)$/.test((node as Element).tagName ?? '')) return;
    [...node.childNodes].forEach(walk);
  };
  walk(page.body);
  return [page.body.innerHTML, places];
}

/** The words of an answer. A place in the file that they name goes there when it is pressed. */
export function PlacedText<Place>({
  text,
  className = '',
  title,
  placesIn,
  onGoTo,
}: {
  text: string;
  className?: string;
  /** What pressing a place does. */
  title: string;
  placesIn: (words: string) => NamedPlace<Place>[];
  onGoTo: (place: Place) => void;
}) {
  const [html, places, rich] = useMemo(() => {
    // Only the Word converter's allowlisted markup gets in, or plain text.
    const own = wordMarkdownHtml(text);
    return [...withPlaces(own || escaped(text), placesIn, title), Boolean(own)] as const;
    // What the places are is known when the answer is there, and stays.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [text, title]);
  const Block = rich ? 'div' : 'pre';
  return (
    <Block
      className={rich ? `word-rich-text ${className}` : className}
      onClick={(event) => {
        const { place } = (event.target as HTMLElement).dataset;
        if (place !== undefined) onGoTo(places[Number(place)]);
      }}
      dangerouslySetInnerHTML={{ __html: html }}
    />
  );
}
