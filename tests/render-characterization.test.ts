import { beforeAll, describe, expect, it } from 'vitest';
import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { renderDeck } from '../src/presentation/render';
import { setUiLanguage } from '../src/i18n';
import { renderConfigs, renderContext, renderDeckFixture } from './render-fixture';

// Pins the exported PPTX while the renderer is refactored: a changed fingerprint means changed output.
// Set DUMP_RENDER=<dir> to write the normalized XML for inspection.
// pptxgenjs numbers charts and their workbooks with a counter shared across renders in one
// process, so a second render writes chart2.xml. Only that numbering is normalized.
const renumber = (value: string) =>
  value
    .replace(/\bchart\d+\.xml/g, 'chart#.xml')
    .replace(/Microsoft_Excel_Worksheet\d+/g, 'Microsoft_Excel_Worksheet#');
const normalize = (xml: string) =>
  renumber(xml)
    .replace(
      /\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}/g,
      '{GUID}',
    )
    .replace(/(creationId\b[^>]*?\bid=")\d+(")/g, '$1N$2');

function files(base64: string): Record<string, string> {
  const zip = unzipSync(Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)));
  const out: Record<string, string> = {};
  for (const [name, bytes] of Object.entries(zip)) {
    if (/^ppt\/(slides|charts|notesSlides)\/[^/]+\.xml$/.test(name))
      out[renumber(name)] = normalize(strFromU8(bytes));
    if (/^ppt\/embeddings\/.+\.xlsx$/.test(name))
      out[`${renumber(name)}!sheet1`] = normalize(
        strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']),
      );
  }
  return Object.fromEntries(Object.entries(out).sort(([a], [b]) => a.localeCompare(b)));
}

const fingerprint = (xml: string) =>
  `sha256:${createHash('sha256').update(xml).digest('hex')} ${xml.length}`;
/** The XML with its colours blanked: a new look may change those, and nothing else. */
const uncoloured = (xml: string) => xml.replace(/(<a:srgbClr val=")[0-9A-Fa-f]{6}/g, '$1');

// Layout work may change slide geometry, but never these: the chart, table and image-only slides
// (one-line titles), charts, notes and embedded sheets. Their colours follow the look, so they are
// left out here. Unlike the snapshot, this map is never regenerated with -u.
const FROZEN: Record<keyof typeof renderConfigs, Record<string, string>> = {
  wide: {
    'ppt/charts/chart#.xml':
      'sha256:8f6a817c2155c9475cab207a9a38b4d666c38e7c299acc167baf7e9ffa1a6804 6996',
    'ppt/embeddings/Microsoft_Excel_Worksheet#.xlsx!sheet1':
      'sha256:1c006c685f11d741569f283e63d4094ac2b4ede54f401eca3a42e19df54f20b2 1079',
    'ppt/notesSlides/notesSlide1.xml':
      'sha256:22ba277b9f873d1d4e7541fe9638ea08ef160e6f458a9debea725ea29effc5eb 1639',
    'ppt/notesSlides/notesSlide2.xml':
      'sha256:0193342e474bf3aa7048d384e2b3a4c652930b56b2211c3042cb9b21cc076f4f 1634',
    'ppt/notesSlides/notesSlide3.xml':
      'sha256:037debae40ce5e7c77ad401db273bfd399edaf00f127b06f3a86fb52563240e3 1637',
    'ppt/notesSlides/notesSlide4.xml':
      'sha256:7f405019af1ef0048f4cd6c1ef47ab86b5b89fa85ad8b622e46fe85e22b19b26 1637',
    'ppt/notesSlides/notesSlide5.xml':
      'sha256:1fe8e3572519a52836e4211dcacbb59b47196f6e5327a3d0f429b55f13b2ed4a 1637',
    'ppt/notesSlides/notesSlide6.xml':
      'sha256:aac7c0dc916a5374c74b78b35b4b2b4d712a78dfb3328a51958a63939721d910 1637',
    'ppt/notesSlides/notesSlide7.xml':
      'sha256:41963cc659a84710b3180942957cf5b0a635865bdd5fffc4acedab8cb9576a8d 1637',
    'ppt/notesSlides/notesSlide8.xml':
      'sha256:0e2a8bc212151b437f316993e6718797f2b60e0a5f32afd534457ae25b1eee32 1634',
    'ppt/notesSlides/notesSlide9.xml':
      'sha256:b3e41ad19c4bff8ad76d3949fc091292d99cbee68d292732dcc5aed1d959a2be 1633',
    'ppt/notesSlides/notesSlide10.xml':
      'sha256:61a4e8c74fb1eae4408bc6032d3b91fe0dbe8ed3e106712a7ead1491e718eec2 1635',
    'ppt/notesSlides/notesSlide11.xml':
      'sha256:e3ced2875214e054314502e8411fe5540e54d2605dbea9a5982e76475868cda0 1634',
    'ppt/notesSlides/notesSlide12.xml':
      'sha256:3f3a78fbfe27ebabbbe6e1c7ad21c674e9631598356847df760cbc823e98f297 1638',
    'ppt/slides/slide8.xml':
      'sha256:5f718b3a8ccbd4668535a3eaf0a71427fc2f4e8eb781f72a3adeaffcb122012c 4968',
    'ppt/slides/slide10.xml':
      'sha256:d3b2d87798d4a59ee44b6abb8b092b03b5a8792aa12e698a537a901d3dd05109 18704',
    'ppt/slides/slide11.xml':
      'sha256:014629e7f7dc5d636d408ab69fd1aae784e164574e55459448a0f6178ae61555 4021',
  },
  standard: {
    'ppt/charts/chart#.xml':
      'sha256:8f6a817c2155c9475cab207a9a38b4d666c38e7c299acc167baf7e9ffa1a6804 6996',
    'ppt/embeddings/Microsoft_Excel_Worksheet#.xlsx!sheet1':
      'sha256:1c006c685f11d741569f283e63d4094ac2b4ede54f401eca3a42e19df54f20b2 1079',
    'ppt/notesSlides/notesSlide1.xml':
      'sha256:22ba277b9f873d1d4e7541fe9638ea08ef160e6f458a9debea725ea29effc5eb 1639',
    'ppt/notesSlides/notesSlide2.xml':
      'sha256:0193342e474bf3aa7048d384e2b3a4c652930b56b2211c3042cb9b21cc076f4f 1634',
    'ppt/notesSlides/notesSlide3.xml':
      'sha256:037debae40ce5e7c77ad401db273bfd399edaf00f127b06f3a86fb52563240e3 1637',
    'ppt/notesSlides/notesSlide4.xml':
      'sha256:7f405019af1ef0048f4cd6c1ef47ab86b5b89fa85ad8b622e46fe85e22b19b26 1637',
    'ppt/notesSlides/notesSlide5.xml':
      'sha256:1fe8e3572519a52836e4211dcacbb59b47196f6e5327a3d0f429b55f13b2ed4a 1637',
    'ppt/notesSlides/notesSlide6.xml':
      'sha256:aac7c0dc916a5374c74b78b35b4b2b4d712a78dfb3328a51958a63939721d910 1637',
    'ppt/notesSlides/notesSlide7.xml':
      'sha256:41963cc659a84710b3180942957cf5b0a635865bdd5fffc4acedab8cb9576a8d 1637',
    'ppt/notesSlides/notesSlide8.xml':
      'sha256:0e2a8bc212151b437f316993e6718797f2b60e0a5f32afd534457ae25b1eee32 1634',
    'ppt/notesSlides/notesSlide9.xml':
      'sha256:b3e41ad19c4bff8ad76d3949fc091292d99cbee68d292732dcc5aed1d959a2be 1633',
    'ppt/notesSlides/notesSlide10.xml':
      'sha256:61a4e8c74fb1eae4408bc6032d3b91fe0dbe8ed3e106712a7ead1491e718eec2 1635',
    'ppt/notesSlides/notesSlide11.xml':
      'sha256:e3ced2875214e054314502e8411fe5540e54d2605dbea9a5982e76475868cda0 1634',
    'ppt/notesSlides/notesSlide12.xml':
      'sha256:3f3a78fbfe27ebabbbe6e1c7ad21c674e9631598356847df760cbc823e98f297 1638',
    'ppt/slides/slide8.xml':
      'sha256:b23c7dc02cb58b43726f0647a9624c17ff47c6571412c70364bdfe2ff8b6a1f6 4696',
    'ppt/slides/slide10.xml':
      'sha256:eb865477fb851948adeaa53589dd0b78799f2cbfa50b2f0d182c189e8c810c25 18538',
    'ppt/slides/slide11.xml':
      'sha256:3cbbb57a28504b3497d6370de43460575d74c912836b845a0e6f288a29de6827 3840',
  },
};

type Rendered = {
  stable: boolean;
  files: Record<string, string>;
  uncoloured: Record<string, string>;
};
let rendering: Promise<Record<string, Rendered>> | undefined;
/** Renders every config twice, once per test file. */
const renderAll = () =>
  (rendering ??= (async () => {
    const out: Record<string, Rendered> = {};
    for (const [name, { theme, size }] of Object.entries(renderConfigs)) {
      const first = files(await renderDeck(renderDeckFixture, renderContext, theme, size));
      const second = files(await renderDeck(renderDeckFixture, renderContext, theme, size));
      if (process.env.DUMP_RENDER)
        for (const [path, xml] of Object.entries(first)) {
          const target = join(process.env.DUMP_RENDER, name, path);
          mkdirSync(dirname(target), { recursive: true });
          writeFileSync(target, xml);
        }
      out[name] = {
        stable: JSON.stringify(first) === JSON.stringify(second),
        files: Object.fromEntries(
          Object.entries(first).map(([path, xml]) => [path, fingerprint(xml)]),
        ),
        uncoloured: Object.fromEntries(
          Object.entries(first).map(([path, xml]) => [path, fingerprint(uncoloured(xml))]),
        ),
      };
    }
    return out;
  })());

beforeAll(() => setUiLanguage('zh-CN'));

describe('exported PPTX', () => {
  it('stays byte-for-byte the same for every layout, arrangement, size and theme', async () => {
    const rendered = await renderAll();
    const result = Object.fromEntries(
      Object.entries(rendered).map(([name, { stable, files }]) => {
        expect(stable, `${name} renders the same twice`).toBe(true);
        return [name, files];
      }),
    );
    expect(Object.keys(result.wide).filter((p) => p.startsWith('ppt/slides/'))).toHaveLength(12);
    expect(result).toMatchSnapshot();
  });

  it('charts, tables, notes and sheets never change', async () => {
    const rendered = await renderAll();
    for (const [name, frozen] of Object.entries(FROZEN))
      for (const [path, value] of Object.entries(frozen))
        expect(rendered[name].uncoloured[path], `${name} ${path}`).toBe(value);
  });
});
