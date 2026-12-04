import { beforeAll, describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { readTemplateArt, type Box } from '../src/presentation/template-art';
import { setUiLanguage } from '../src/i18n';
import { EMU, TEMPLATE_ART, templateBytes, type TemplateFixture } from './template-fixture';

const read = async (options: TemplateFixture = {}) =>
  readTemplateArt(new Blob([await templateBytes(options)]));
// The fixture page: 13.333 × 7.5 in.
const W = 12192000,
  H = 6858000;
type Emu = { x: number; y: number; w: number; h: number };
const fraction = (b: Emu): Box => ({ x: b.x / W, y: b.y / H, w: b.w / W, h: b.h / H });
const inches = (b: Emu) => ({ x: b.x / EMU, y: b.y / EMU, w: b.w / EMU, h: b.h / EMU });
const expectBox = (actual: Box, expected: Box) =>
  (['x', 'y', 'w', 'h'] as const).forEach((k) => expect(actual[k]).toBeCloseTo(expected[k], 6));

beforeAll(() => setUiLanguage('zh-CN'));

describe('template art', () => {
  it('finds nothing to carry in a template without art', async () => {
    expect(await read()).toBeUndefined();
  });

  it('uses Title Only for content slides and Title Slide for covers', async () => {
    const art = (await read({ art: true }))!;
    expect(art.layouts).toEqual({
      content: 'ppt/slideLayouts/slideLayout2.xml',
      cover: 'ppt/slideLayouts/slideLayout1.xml',
      // Without a Section Header, section slides are content slides.
      section: 'ppt/slideLayouts/slideLayout2.xml',
    });
    expect(art.size).toEqual({ width: 960, height: 540 });
  });

  it('frames content by the title and body placeholders, and covers by the title slide', async () => {
    const { frame } = (await read({ art: true }))!;
    const { title, body } = TEMPLATE_ART;
    const left = Math.min(title.x, body.x);
    expectBox(
      frame.content,
      fraction({
        x: left,
        y: title.y,
        w: Math.max(title.x + title.w, body.x + body.w) - left,
        h: body.y + body.h - title.y,
      }),
    );
    expectBox(frame.cover!.title, fraction(TEMPLATE_ART.coverTitle));
    expectBox(frame.cover!.subtitle!, fraction(TEMPLATE_ART.coverSubtitle));
  });

  it("takes cover text colours from the title slide's placeholders", async () => {
    const { frame } = (await read({ art: true }))!;
    expect(frame.cover).toMatchObject({ titleColor: '#FFFFFF', subtitleColor: '#FFFFFF' });
  });

  it("reads cover text colours through the title slide's own colour map", async () => {
    // No colours in the placeholders: the master's text styles (tx1) on an inverted map.
    const { frame } = (await read({ art: true, coverColorMap: true }))!;
    expect(frame.cover).toMatchObject({ titleColor: '#FFFFFF', subtitleColor: '#FFFFFF' });
  });

  it('reads a Section Header layout for section slides', async () => {
    const { layouts, frame, art } = (await read({ art: true, section: true }))!;
    expect(layouts.section).toBe('ppt/slideLayouts/slideLayout3.xml');
    expectBox(frame.section!.title, fraction(TEMPLATE_ART.sectionTitle));
    expectBox(frame.section!.subtitle!, fraction(TEMPLATE_ART.sectionBody));
    expect(frame.section).toMatchObject({ titleColor: '#FFFFFF', subtitleColor: '#FFFFFF' });
    // The layout's own stripe, drawn over the master's logo and footer band.
    const stripe = art.section.elements.find(
      (e) => e.kind === 'rect' && Math.abs(e.box.w - TEMPLATE_ART.stripe.w / EMU) < 1e-6,
    );
    expect(stripe?.box.h).toBeCloseTo(TEMPLATE_ART.stripe.h / EMU, 6);
    expect(art.section.background?.kind).toBe('solid');
  });

  it('uses the content layout for section slides without a Section Header', async () => {
    const { layouts, frame, art } = (await read({ art: true }))!;
    expect(layouts.section).toBe(layouts.content);
    expect(frame.section).toBeUndefined();
    expect(art.section).toEqual(art.content);
  });

  it('collects pictures, shapes and backgrounds to draw in the preview', async () => {
    const { art } = (await read({ art: true }))!;
    // Placeholders and the EMF mark are not drawn.
    expect(art.content.elements.map((e) => e.kind)).toEqual(['image', 'rect']);
    const [logo, band] = art.content.elements;
    expect(logo.kind === 'image' && logo.data).toMatch(/^data:image\/png;base64,/);
    expectBox(logo.box, inches(TEMPLATE_ART.logo));
    expect(band.kind === 'rect' && band.fill).toBe('0F4C81');
    expectBox(band.box, inches(TEMPLATE_ART.band));
    expect(art.content.background).toBeUndefined();
    expect(art.cover.background?.kind).toBe('picture');
    expect(art.cover.background?.kind === 'picture' && art.cover.background.data).toMatch(
      /^data:image\/png;base64,/,
    );
    expect(art.cover.elements.map((e) => e.kind)).toEqual(['image', 'rect']);
  });

  it('keeps the template without its slides, notes or sections', async () => {
    const art = (await read({ art: true, sample: true, template: true }))!;
    const files = unzipSync(art.bytes);
    const parts = Object.keys(files);
    expect(parts.filter((p) => /^ppt\/(slides|notesSlides)\//.test(p))).toEqual([]);
    expect(parts).toEqual(
      expect.arrayContaining([
        'ppt/slideMasters/slideMaster1.xml',
        'ppt/slideLayouts/slideLayout1.xml',
        'ppt/slideLayouts/slideLayout2.xml',
        'ppt/theme/theme1.xml',
        'ppt/media/logo.png',
        'ppt/media/cover.png',
        'ppt/media/mark.emf',
        'ppt/notesMasters/notesMaster1.xml',
      ]),
    );
    const presentation = strFromU8(files['ppt/presentation.xml']);
    expect(presentation).not.toContain('<p:sldId ');
    expect(presentation).not.toContain('sectionLst');
    const types = strFromU8(files['[Content_Types].xml']);
    expect(types).toContain('presentationml.presentation.main+xml');
    expect(types).not.toContain('template.main+xml');
    expect(types).not.toContain('/ppt/slides/');
    expect(strFromU8(files['ppt/_rels/presentation.xml.rels'])).not.toMatch(
      /relationships\/slide"/,
    );
  });
});
