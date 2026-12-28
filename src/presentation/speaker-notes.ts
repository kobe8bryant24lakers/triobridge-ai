import { strFromU8, unzipSync } from 'fflate';
import { A, bytes64, nodes, P } from './package-xml';

const NOTES = /^ppt\/notesSlides\/[^/]+\.xml$/;

/** The speaker notes in the file of one slide, a paragraph a line. */
export function notesIn(file: string): string {
  // Only that part is unpacked: a slide can have large pictures.
  const parts = unzipSync(bytes64(file), {
    filter: ({ name, originalSize }) => NOTES.test(name) && originalSize < 5_000_000,
  });
  const [part] = Object.values(parts);
  if (!part) return '';
  const page = new DOMParser().parseFromString(strFromU8(part), 'application/xml');
  const box = nodes(page, P, 'sp').find((shape) =>
    nodes(shape, P, 'ph').some((place) => place.getAttribute('type') === 'body'),
  );
  if (!box) return '';
  const words = (paragraph: Element) =>
    Array.from(paragraph.children)
      .map((one) =>
        one.localName === 'br'
          ? '\n'
          : nodes(one, A, 't')
              .map(({ textContent }) => textContent)
              .join(''),
      )
      .join('');
  return nodes(box, A, 'p').map(words).join('\n').trim();
}
