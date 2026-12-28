import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { DEFAULT_THEME } from '../src/presentation/design-themes';
import { forWindow, ownBackground } from '../src/presentation/package-background';
import { base64, bytes64 } from '../src/presentation/package-xml';
import { renderDeck } from '../src/presentation/render';
import type { DeckSlide } from '../src/presentation/types';
import { PNG } from './helpers/slide-file';

const slide = (title: string, more: Partial<DeckSlide> = {}): DeckSlide => ({
  ...{ title, layout: 'closing', notes: '', sources: [], ...more },
});
const picture = {
  ...{ id: 'p1', name: 'Sea', kind: 'image' as const, text: '', tables: [] },
  image: { data: `data:image/png;base64,${PNG}`, modelData: '', width: 2, height: 1 },
};
const write = (slides: DeckSlide[], theme = DEFAULT_THEME) =>
  renderDeck({ title: 'T', slides }, { materials: [picture], includeImages: false }, theme);
/** The file of one slide with this written into it. */
async function with_(slides: DeckSlide[], change: (xml: string) => string) {
  const files = unzipSync(bytes64(await write(slides)));
  const path = 'ppt/slides/slide1.xml';
  files[path] = strToU8(change(strFromU8(files[path])));
  return base64(zipSync(files));
}
const image = { kind: 'image' as const, imageId: 'p1', transparency: 30 };

describe('what a slide has behind it of its own', () => {
  it('is a color or a picture that can be set again', async () => {
    expect(ownBackground(await write([slide('A')]))).toEqual({
      ...{ fill: { kind: 'solid', color: '#FAFBFE' }, plain: false, special: false },
    });
    expect(ownBackground(await write([slide('A', { background: image })]))).toEqual({
      fill: { kind: 'image', imageBase64: PNG, transparency: 30 },
      plain: false,
      special: false,
    });
  });

  it('is nothing where the slide shows what its master has, or hides only its drawings', async () => {
    const bare = (xml: string) => xml.replace(/<p:bg>.*?<\/p:bg>/s, '');
    expect(ownBackground(await with_([slide('A')], bare))).toEqual({
      plain: false,
      special: false,
    });
    const hidden = (xml: string) => bare(xml).replace('<p:sld ', '<p:sld showMasterSp="0" ');
    expect(ownBackground(await with_([slide('A')], hidden))).toEqual({
      plain: true,
      special: false,
    });
  });

  it('is special where it can’t be set again as it is', async () => {
    const night = { kind: 'gradient' as const, from: '#18262D', to: '#2447A8' };
    expect(ownBackground(await write([slide('A', { background: night })])).special).toBe(true);
    // A part of a picture, or one laid like tiles.
    const cropped = (xml: string) => xml.replace('<a:fillRect/>', '<a:fillRect l="-20000"/>');
    const tiled = (xml: string) =>
      xml.replace('<a:stretch><a:fillRect/></a:stretch>', '<a:tile tx="0" ty="0"/>');
    for (const change of [cropped, tiled]) {
      const file = await with_([slide('A', { background: image })], change);
      expect(ownBackground(file)).toEqual({ plain: false, special: true });
    }
  });
});

describe('slides that go in through the window', () => {
  it('bring their pictures as objects at the back, and tell their colors', async () => {
    const night = { kind: 'gradient' as const, from: '#18262D', to: '#2447A8' };
    const deck = [slide('A'), slide('B', { background: night }), slide('C', { background: image })];
    const file = await write(deck);
    const { base64: made, backgrounds } = forWindow(file);
    expect(backgrounds).toEqual([{ kind: 'solid', color: '#FAFBFE' }, night, null]);
    const [before, after] = [file, made].map((one) => unzipSync(bytes64(one)));
    expect(strFromU8(after['ppt/slides/slide1.xml'])).toBe(
      strFromU8(before['ppt/slides/slide1.xml']),
    );
    const xml = strFromU8(after['ppt/slides/slide3.xml']);
    expect(xml).not.toContain('<p:bg>');
    const tree = /<p:spTree>.*?<\/p:grpSpPr>(<p:\w+>)/s.exec(xml)!;
    expect(tree[1]).toBe('<p:pic>');
    expect(xml).toContain('<a:ext cx="12192000" cy="6858000"/>');
    expect(xml).toContain('<a:alphaModFix amt="70000"/>');
    // Its number is its own.
    const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map(([, id]) => id);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('are left alone where there is no picture', async () => {
    const file = await write([slide('A')]);
    expect(forWindow(file).base64).toBe(file);
  });
});
