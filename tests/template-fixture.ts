import PptxGenJS from 'pptxgenjs';
import { strFromU8, strToU8, unzipSync, zipSync, zlibSync } from 'fflate';

// Builds a company-template file from a pptxgenjs deck by editing its theme, master and
// presentation parts as text, so it runs in Vitest (jsdom) and in Playwright (Node).

export interface TemplateFonts {
  latin?: string;
  ea?: string;
  hans?: string;
  hant?: string;
}
type Slot = 'dk1' | 'lt1' | 'dk2' | 'lt2' | `accent${1 | 2 | 3 | 4 | 5 | 6}`;
export interface TemplateFixture {
  colors?: Partial<Record<Slot, string>>;
  /** Attributes for the master's p:clrMap, replacing the standard mapping. */
  clrMap?: string;
  fonts?: { major?: TemplateFonts; minor?: TemplateFonts };
  /** A raw <p:bg> element for the master. */
  background?: string;
  /** Slide size in EMU; PowerPoint's default 13.333 × 7.5 in when left out. */
  size?: { cx: number; cy: number };
  /** Marks the main part as a template (.potx). */
  template?: boolean;
  /** false removes the master's theme relationship. */
  theme?: false;
  /** Keeps pptxgenjs's own Office colour scheme (system colours for dark 1 and light 1). */
  officeColors?: true;
  /** The scheme colour of the master's title style, in place of tx1. */
  titleColor?: string;
  /**
   * Master art: title and body placeholders, a grouped logo picture at top right, a footer band
   * and an EMF mark; a Title Slide layout with a picture background and a Title Only layout.
   */
  art?: true;
  /**
   * With art: the Title Slide inverts the colour map (as dark title slides often do) instead of
   * giving its placeholders white text.
   */
  coverColorMap?: true;
  /**
   * With art: a Section Header layout on a dark background, with an accent stripe on its left and
   * white text in its title and text placeholders.
   */
  section?: true;
  /** Gives the template's own sample slide notes and a section list. */
  sample?: true;
  /** false removes the notes master and every notes slide. */
  notesMaster?: false;
}

/** EMU per inch. */
export const EMU = 914400;
/** Where the fixture's art sits, in EMU: the logo group and the footer band. */
export const TEMPLATE_ART = {
  logo: { x: 10668000, y: 152400, w: 1219200, h: 457200 },
  band: { x: 0, y: 6400800, w: 12192000, h: 457200 },
  title: { x: 838200, y: 365125, w: 9601200, h: 1325563 },
  body: { x: 838200, y: 1825625, w: 10515600, h: 4351338 },
  coverTitle: { x: 1524000, y: 1122363, w: 9144000, h: 2387600 },
  coverSubtitle: { x: 1524000, y: 3602038, w: 9144000, h: 1655762 },
  /** The Section Header layout's accent stripe and its title and text placeholders. */
  stripe: { x: 0, y: 0, w: 304800, h: 6400800 },
  sectionTitle: { x: 831850, y: 1709738, w: 10515600, h: 2852737 },
  sectionBody: { x: 831850, y: 4589463, w: 10515600, h: 1500187 },
};
/** A solid-colour PNG, so the art is visible in previews and screenshots. */
function solidPng(width: number, height: number, rgb: [number, number, number]) {
  const table = Array.from({ length: 256 }, (_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  });
  const crc = (data: Uint8Array) => {
    let c = 0xffffffff;
    for (const byte of data) c = table[(c ^ byte) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(12 + data.length);
    const view = new DataView(out.buffer);
    view.setUint32(0, data.length);
    out.set(strToU8(type), 4);
    out.set(data, 8);
    view.setUint32(8 + data.length, crc(out.subarray(4, 8 + data.length)));
    return out;
  };
  const header = new Uint8Array(13);
  const hv = new DataView(header.buffer);
  hv.setUint32(0, width);
  hv.setUint32(4, height);
  header.set([8, 2, 0, 0, 0], 8);
  const rows = new Uint8Array(height * (1 + width * 3));
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++) rows.set(rgb, y * (1 + width * 3) + 1 + x * 3);
  const parts = [
    new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', header),
    chunk('IDAT', zlibSync(rows)),
    chunk('IEND', new Uint8Array()),
  ];
  const png = new Uint8Array(parts.reduce((n, part) => n + part.length, 0));
  let at = 0;
  for (const part of parts) {
    png.set(part, at);
    at += part.length;
  }
  return png;
}

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const xfrm = (b: { x: number; y: number; w: number; h: number }) =>
  `<a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.w}" cy="${b.h}"/></a:xfrm>`;
const placeholder = (
  id: number,
  name: string,
  ph: string,
  box?: { x: number; y: number; w: number; h: number },
  /** A scheme colour the placeholder's text uses, as a layout over a dark picture sets. */
  textColor?: string,
) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr>` +
  `<p:spPr>${box ? xfrm(box) : ''}</p:spPr><p:txBody><a:bodyPr/>${
    textColor
      ? `<a:lstStyle><a:lvl1pPr><a:defRPr><a:solidFill><a:schemeClr val="${textColor}"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>`
      : '<a:lstStyle/>'
  }<a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>`;
const TREE_START =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const MASTER_ART =
  placeholder(2, 'Title Placeholder 1', '<p:ph type="title"/>', TEMPLATE_ART.title) +
  placeholder(3, 'Text Placeholder 2', '<p:ph type="body" idx="1"/>', TEMPLATE_ART.body) +
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Logo"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${TEMPLATE_ART.logo.x}" y="${TEMPLATE_ART.logo.y}"/><a:ext cx="${TEMPLATE_ART.logo.w}" cy="${TEMPLATE_ART.logo.h}"/><a:chOff x="0" y="0"/><a:chExt cx="2438400" cy="914400"/></a:xfrm></p:grpSpPr>` +
  '<p:pic><p:nvPicPr><p:cNvPr id="5" name="Logo picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2438400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:grpSp>' +
  `<p:sp><p:nvSpPr><p:cNvPr id="6" name="Footer band"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(TEMPLATE_ART.band)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>` +
  '<p:pic><p:nvPicPr><p:cNvPr id="7" name="Vector mark"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdEmf"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="152400" y="6477000"/><a:ext cx="304800" cy="304800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
const INVERTED_MAP =
  'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
/** White text on a dark picture: in the placeholders, or by inverting the colour map. */
const titleSlide = (inverted: boolean) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${NS} type="title" preserve="1"><p:cSld name="Title Slide"><p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdCover"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>${TREE_START}` +
  placeholder(
    2,
    'Title 1',
    '<p:ph type="ctrTitle"/>',
    TEMPLATE_ART.coverTitle,
    inverted ? undefined : 'bg1',
  ) +
  placeholder(
    3,
    'Subtitle 2',
    '<p:ph type="subTitle" idx="1"/>',
    TEMPLATE_ART.coverSubtitle,
    inverted ? undefined : 'bg1',
  ) +
  `</p:spTree></p:cSld><p:clrMapOvr>${inverted ? `<a:overrideClrMapping ${INVERTED_MAP}/>` : '<a:masterClrMapping/>'}</p:clrMapOvr></p:sldLayout>`;
const TITLE_ONLY = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${NS} type="titleOnly" preserve="1"><p:cSld name="Title Only">${TREE_START}${placeholder(2, 'Title 1', '<p:ph type="title"/>')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
const SECTION_HEADER =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${NS} type="secHead" preserve="1"><p:cSld name="Section Header"><p:bg><p:bgPr><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>${TREE_START}` +
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Section stripe"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(TEMPLATE_ART.stripe)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>` +
  placeholder(3, 'Title 1', '<p:ph type="title"/>', TEMPLATE_ART.sectionTitle, 'bg1') +
  placeholder(
    4,
    'Text Placeholder 2',
    '<p:ph type="body" idx="1"/>',
    TEMPLATE_ART.sectionBody,
    'bg1',
  ) +
  `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
const layoutRels = (extra = '') =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/slideMaster" Target="../slideMasters/slideMaster1.xml"/>${extra}</Relationships>`;

export const TEMPLATE_COLORS: Record<Slot, string> = {
  dk1: '1F2937',
  lt1: 'FFFFFF',
  dk2: '334155',
  lt2: 'F1F5F9',
  accent1: 'C8102E',
  accent2: '0F4C81',
  accent3: '2E8B57',
  accent4: 'F2A900',
  accent5: '6B4C9A',
  accent6: '00A3AD',
};
export const TEMPLATE_FONTS = {
  major: { latin: 'Montserrat', hans: '思源黑体' },
  minor: { latin: 'Source Sans 3', ea: '微软雅黑' },
};

const SLOTS = Object.keys(TEMPLATE_COLORS) as Slot[];
const fontXml = (tag: string, f: TemplateFonts = {}) =>
  `<a:${tag}><a:latin typeface="${f.latin ?? 'Calibri'}"/><a:ea typeface="${f.ea ?? ''}"/>` +
  `<a:cs typeface=""/>${f.hans ? `<a:font script="Hans" typeface="${f.hans}"/>` : ''}` +
  `${f.hant ? `<a:font script="Hant" typeface="${f.hant}"/>` : ''}</a:${tag}>`;

export async function templateBytes(
  options: TemplateFixture = {},
): Promise<Uint8Array<ArrayBuffer>> {
  const pptx = new PptxGenJS();
  pptx.addSlide().addText('模板示例', { x: 1, y: 1, w: 3, h: 1 });
  const base64 = (await pptx.write({ outputType: 'base64' })) as string;
  const files = unzipSync(Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)));
  const edit = (path: string, change: (xml: string) => string) => {
    files[path] = strToU8(change(strFromU8(files[path])));
  };
  const colors = { ...TEMPLATE_COLORS, ...options.colors };
  const fonts = options.fonts ?? TEMPLATE_FONTS;
  edit('ppt/theme/theme1.xml', (xml) =>
    xml
      .replace(/<a:clrScheme[\s\S]*?<\/a:clrScheme>/, (office) =>
        options.officeColors
          ? office
          : `<a:clrScheme name="Company">${SLOTS.map(
              (slot) => `<a:${slot}><a:srgbClr val="${colors[slot]}"/></a:${slot}>`,
            ).join(
              '',
            )}<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>`,
      )
      .replace(/<a:majorFont>[\s\S]*?<\/a:majorFont>/, fontXml('majorFont', fonts.major))
      .replace(/<a:minorFont>[\s\S]*?<\/a:minorFont>/, fontXml('minorFont', fonts.minor)),
  );
  const master = 'ppt/slideMasters/slideMaster1.xml';
  if (options.background)
    edit(master, (xml) => xml.replace(/<p:cSld([^>]*)>/, `<p:cSld$1>${options.background}`));
  if (options.titleColor)
    edit(master, (xml) =>
      xml.replace(
        /(<p:titleStyle>[\s\S]*?<a:defRPr[^>]*><a:solidFill>)<a:schemeClr val="tx1"\/>/,
        `$1<a:schemeClr val="${options.titleColor}"/>`,
      ),
    );
  if (options.clrMap)
    edit(master, (xml) => xml.replace(/<p:clrMap[^>]*\/>/, `<p:clrMap ${options.clrMap}/>`));
  const size = options.size ?? { cx: 12192000, cy: 6858000 };
  edit('ppt/presentation.xml', (xml) =>
    xml.replace(/<p:sldSz[^>]*\/>/, `<p:sldSz cx="${size.cx}" cy="${size.cy}"/>`),
  );
  if (options.template)
    edit('[Content_Types].xml', (xml) =>
      xml.replace('presentationml.presentation.main+xml', 'presentationml.template.main+xml'),
    );
  if (options.art) {
    files['ppt/media/logo.png'] = solidPng(80, 30, [200, 16, 46]);
    files['ppt/media/cover.png'] = solidPng(16, 9, [15, 76, 129]);
    files['ppt/media/mark.emf'] = strToU8('EMF stand-in');
    edit(master, (xml) => xml.replace('</p:spTree>', MASTER_ART + '</p:spTree>'));
    edit('ppt/slideMasters/_rels/slideMaster1.xml.rels', (xml) =>
      xml.replace(
        '</Relationships>',
        `<Relationship Id="rIdL2" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>` +
          `<Relationship Id="rIdLogo" Type="${REL}/image" Target="../media/logo.png"/>` +
          `<Relationship Id="rIdEmf" Type="${REL}/image" Target="../media/mark.emf"/></Relationships>`,
      ),
    );
    edit(master, (xml) =>
      xml.replace(
        '</p:sldLayoutIdLst>',
        '<p:sldLayoutId id="2147483650" r:id="rIdL2"/></p:sldLayoutIdLst>',
      ),
    );
    files['ppt/slideLayouts/slideLayout1.xml'] = strToU8(
      titleSlide(Boolean(options.coverColorMap)),
    );
    files['ppt/slideLayouts/_rels/slideLayout1.xml.rels'] = strToU8(
      layoutRels(`<Relationship Id="rIdCover" Type="${REL}/image" Target="../media/cover.png"/>`),
    );
    files['ppt/slideLayouts/slideLayout2.xml'] = strToU8(TITLE_ONLY);
    files['ppt/slideLayouts/_rels/slideLayout2.xml.rels'] = strToU8(layoutRels());
    edit('[Content_Types].xml', (xml) =>
      xml.replace(
        '</Types>',
        '<Default Extension="emf" ContentType="image/x-emf"/><Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>',
      ),
    );
  }
  if (options.art && options.section) {
    edit('ppt/slideMasters/_rels/slideMaster1.xml.rels', (xml) =>
      xml.replace(
        '</Relationships>',
        `<Relationship Id="rIdL3" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout3.xml"/></Relationships>`,
      ),
    );
    edit(master, (xml) =>
      xml.replace(
        '</p:sldLayoutIdLst>',
        '<p:sldLayoutId id="2147483651" r:id="rIdL3"/></p:sldLayoutIdLst>',
      ),
    );
    files['ppt/slideLayouts/slideLayout3.xml'] = strToU8(SECTION_HEADER);
    files['ppt/slideLayouts/_rels/slideLayout3.xml.rels'] = strToU8(layoutRels());
    edit('[Content_Types].xml', (xml) =>
      xml.replace(
        '</Types>',
        '<Override PartName="/ppt/slideLayouts/slideLayout3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>',
      ),
    );
  }
  if (options.sample) {
    edit('ppt/notesSlides/notesSlide1.xml', (xml) =>
      xml.replace(
        /(<p:ph type="body"[^>]*\/>[\s\S]*?<a:p>)/,
        '$1<a:r><a:t>模板样例备注</a:t></a:r>',
      ),
    );
    edit('ppt/presentation.xml', (xml) =>
      xml.replace(
        '</p:presentation>',
        '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="样例" id="{2B0BC1C6-4B5B-4C47-9C5C-6A3B5A1C2D3E}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst></p:presentation>',
      ),
    );
  }
  if (options.notesMaster === false) {
    for (const path of Object.keys(files))
      if (/^ppt\/(notesMasters|notesSlides)\//.test(path)) delete files[path];
    edit('ppt/presentation.xml', (xml) =>
      xml.replace(/<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>/, ''),
    );
    for (const rels of ['ppt/_rels/presentation.xml.rels', 'ppt/slides/_rels/slide1.xml.rels'])
      edit(rels, (xml) =>
        xml.replace(/<Relationship [^>]*\/(notesMaster|notesSlide)"[^>]*\/>/g, ''),
      );
    edit('[Content_Types].xml', (xml) =>
      xml.replace(/<Override PartName="\/ppt\/(notesMasters|notesSlides)\/[^>]*\/>/g, ''),
    );
  }
  if (options.theme === false)
    edit('ppt/slideMasters/_rels/slideMaster1.xml.rels', (xml) =>
      xml.replace(/<Relationship [^>]*relationships\/theme"[^>]*\/>/, ''),
    );
  return new Uint8Array(zipSync(files));
}
