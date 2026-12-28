import { strToU8, zipSync } from 'fflate';
import { base64 } from '../../src/presentation/package-xml';

const NS =
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
/** A box on the notes page, with its paragraphs. */
export const box = (type: string, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="x"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}"/></p:nvPr></p:nvSpPr><p:spPr/>${body && `<p:txBody><a:bodyPr/>${body}</p:txBody>`}</p:sp>`;
export const run = (text: string) => `<a:r><a:rPr lang="zh-CN"/><a:t>${text}</a:t></a:r>`;
/** The file of one slide as PowerPoint gives it, with these boxes on its notes page. */
export const slideFile = (notes?: string) =>
  base64(
    zipSync({
      'ppt/slides/slide1.xml': strToU8('<p:sld/>'),
      ...(notes !== undefined && {
        'ppt/notesSlides/notesSlide1.xml': strToU8(
          `<p:notes ${NS}><p:cSld><p:spTree>${notes}</p:spTree></p:cSld></p:notes>`,
        ),
      }),
    }),
  );
