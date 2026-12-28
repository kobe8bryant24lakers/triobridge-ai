import { strFromU8, unzipSync } from 'fflate';
import { A, bytes64, child, nodes, P, type OfficePackage } from './package-xml';

const NOTES = /^ppt\/notesSlides\/[^/]+\.xml$/;

/** The text box of a notes page. */
const boxOf = (page: Document) =>
  nodes(page, P, 'sp').find((shape) =>
    nodes(shape, P, 'ph').some((place) => place.getAttribute('type') === 'body'),
  );
/** Makes a paragraph of each line of the notes: PowerPoint drops line feeds within a text. */
export function breakNotes(pkg: OfficePackage, path: string) {
  const [paragraph] = nodes(boxOf(pkg.doc(path)) ?? pkg.doc(path), A, 'p');
  const text = paragraph && nodes(paragraph, A, 't')[0]?.textContent;
  if (!text || !/[\r\n]/.test(text)) return;
  pkg.edit(path);
  const lines = text.split(/\r\n?|\n/).map((line) => {
    const one = paragraph.cloneNode(true) as Element;
    if (line) nodes(one, A, 't')[0].textContent = line;
    else child(one, A, 'r')?.remove();
    return one;
  });
  paragraph.replaceWith(...lines);
}
/** The speaker notes in the file of one slide, a paragraph a line. */
export function notesIn(file: string): string {
  // Only that part is unpacked: a slide can have large pictures.
  const parts = unzipSync(bytes64(file), {
    filter: ({ name, originalSize }) => NOTES.test(name) && originalSize < 5_000_000,
  });
  const [part] = Object.values(parts);
  if (!part) return '';
  const box = boxOf(new DOMParser().parseFromString(strFromU8(part), 'application/xml'));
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
