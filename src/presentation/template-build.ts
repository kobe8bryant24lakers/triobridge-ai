import {
  P,
  R,
  REL,
  OfficePackage,
  base64,
  bytes64,
  element,
  nodes,
  relPath,
  relative,
  resolvePart,
  unpack,
} from './package-xml';
import type { TemplateArt } from './template-art';

const mainOf = (pkg: OfficePackage) => {
  const rel = pkg.rels('').find((r) => r.getAttribute('Type') === R + '/officeDocument')!;
  return pkg.target('', rel.getAttribute('Id'))!;
};

/**
 * Moves a rendered deck's slides into a copy of the template (without its own slides). Each slide
 * keeps its shapes, notes, charts and pictures and points to the template's layout of the kind
 * `layoutOf` gives it (cover, section or content), so the template's masters, layouts, theme and
 * art come with it. Relationship ids are kept, so slide XML is copied unchanged.
 */
export function buildInTemplate(
  rendered: string,
  art: TemplateArt,
  layoutOf: (index: number) => 'cover' | 'section' | 'content',
) {
  const src = new OfficePackage(unpack(bytes64(rendered)));
  const dst = new OfficePackage(unpack(art.bytes));
  const srcMain = mainOf(src),
    dstMain = mainOf(dst);
  const moved = new Map<string, string>();

  /** Copies a part and its content type under a fresh name in the same folder. */
  const place = (part: string) => {
    const known = moved.get(part);
    if (known) return known;
    const slash = part.lastIndexOf('/'),
      file = part.slice(slash + 1),
      dot = file.lastIndexOf('.');
    const ext = dot > 0 ? file.slice(dot) : '';
    const stem = (dot > 0 ? file.slice(0, dot) : file).replace(/[\d-]+$/, '') || 'part';
    const copy = dst.unique(part.slice(0, slash), stem, ext);
    dst.files[copy] = src.files[part];
    const type = src.contentType(part);
    if (type) dst.type(copy, type);
    moved.set(part, copy);
    return copy;
  };
  /** Gives `copy` the relationships of `part`, with the same ids and targets mapped by `to`. */
  const relink = (part: string, copy: string, to: (type: string, target: string) => string) => {
    const doc = document.implementation.createDocument(REL, 'Relationships');
    for (const r of src.rels(part)) {
      const type = r.getAttribute('Type')!,
        id = r.getAttribute('Id')!;
      const external = r.getAttribute('TargetMode') === 'External';
      doc.documentElement.append(
        element(doc, REL, 'Relationship', {
          Id: id,
          Type: type,
          Target: external
            ? r.getAttribute('Target')!
            : relative(copy, to(type, resolvePart(part, r.getAttribute('Target')!))),
          ...(external && { TargetMode: 'External' }),
        }),
      );
    }
    dst.saveDoc(relPath(copy), doc);
  };
  const copyDeep = (part: string): string => {
    const known = moved.get(part);
    if (known) return known;
    const copy = place(part);
    if (src.has(relPath(part))) relink(part, copy, (_type, target) => copyDeep(target));
    return copy;
  };

  const presentation = dst.edit(dstMain);
  let notesMaster = (() => {
    const r = dst.rels(dstMain).find((x) => x.getAttribute('Type') === R + '/notesMaster');
    return r ? dst.target(dstMain, r.getAttribute('Id')) : undefined;
  })();
  /** The template's notes master, or the generated one (with its theme) when it has none. */
  const notesMasterFor = () => {
    if (notesMaster) return notesMaster;
    const r = src.rels(srcMain).find((x) => x.getAttribute('Type') === R + '/notesMaster')!;
    notesMaster = copyDeep(src.target(srcMain, r.getAttribute('Id'))!);
    const list = element(presentation, P, 'p:notesMasterIdLst'),
      entry = element(presentation, P, 'p:notesMasterId');
    entry.setAttributeNS(R, 'r:id', dst.relate(dstMain, notesMaster, R + '/notesMaster'));
    list.append(entry);
    const masters = nodes(presentation, P, 'sldMasterIdLst')[0];
    masters.parentElement!.insertBefore(list, masters.nextSibling);
    return notesMaster;
  };

  let list = nodes(presentation, P, 'sldIdLst')[0];
  if (!list) {
    list = element(presentation, P, 'p:sldIdLst');
    presentation.documentElement.insertBefore(list, nodes(presentation, P, 'sldSz')[0] ?? null);
  }
  const slides = nodes(src.doc(srcMain), P, 'sldId').map((e) =>
    src.target(srcMain, e.getAttributeNS(R, 'id'))!,
  );
  slides.forEach((slide, index) => {
    const copy = place(slide);
    relink(slide, copy, (type, target) => {
      if (type === R + '/slideLayout') return art.layouts[layoutOf(index)];
      if (type !== R + '/notesSlide') return copyDeep(target);
      const notes = place(target);
      relink(target, notes, (kind, to) =>
        kind === R + '/notesMaster'
          ? notesMasterFor()
          : kind === R + '/slide'
            ? copy
            : copyDeep(to),
      );
      return notes;
    });
    const entry = element(presentation, P, 'p:sldId', { id: 256 + index });
    entry.setAttributeNS(R, 'r:id', dst.relate(dstMain, copy, R + '/slide'));
    list.append(entry);
  });
  // The document properties describe the generated deck, not the template.
  for (const prop of ['docProps/core.xml', 'docProps/app.xml'])
    if (src.files[prop] && dst.files[prop]) dst.files[prop] = src.files[prop];
  return base64(dst.pack());
}
