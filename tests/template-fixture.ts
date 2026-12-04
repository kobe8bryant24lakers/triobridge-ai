import PptxGenJS from 'pptxgenjs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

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
}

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
  if (options.theme === false)
    edit('ppt/slideMasters/_rels/slideMaster1.xml.rels', (xml) =>
      xml.replace(/<Relationship [^>]*relationships\/theme"[^>]*\/>/, ''),
    );
  return new Uint8Array(zipSync(files));
}
