import { strToU8, zipSync } from 'fflate';
import { base64, bytes64 } from '../../src/presentation/package-xml';

const NS =
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
/** A box on the notes page, with its paragraphs. */
export const box = (type: string, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}"/></p:nvPr></p:nvSpPr><p:spPr/>${body && `<p:txBody><a:bodyPr/>${body}</p:txBody>`}</p:sp>`;
export const run = (text: string) => `<a:r><a:rPr lang="zh-CN"/><a:t>${text}</a:t></a:r>`;
/** The file of one slide as PowerPoint gives it, with these boxes on its notes page. */
export const slideFile = (notes?: string, slide = '<p:sld/>', media?: string) =>
  base64(
    zipSync({
      'ppt/slides/slide1.xml': strToU8(slide),
      ...(media && {
        'ppt/slides/_rels/slide1.xml.rels': strToU8(
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>`,
        ),
        'ppt/media/image1.png': bytes64(media),
      }),
      ...(notes !== undefined && {
        'ppt/notesSlides/notesSlide1.xml': strToU8(
          `<p:notes ${NS}><p:cSld><p:spTree>${notes}</p:spTree></p:cSld></p:notes>`,
        ),
      }),
    }),
  );
/** A slide with this behind it. */
export const slideWith = (fill: string, attributes = '') =>
  `<p:sld ${NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"${attributes}><p:cSld>${fill && `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`}<p:spTree/></p:cSld></p:sld>`;
/** A picture of two pixels. */
export const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAD0lEQVR4nGP4z8DA8J8BAAcCAf+4ZQ5yAAAAAElFTkSuQmCC';
