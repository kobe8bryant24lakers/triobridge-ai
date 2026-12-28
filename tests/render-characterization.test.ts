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
      'sha256:2c9d15779aa8e7841773fb5a19c43f086ea5b23f1115468bc9bb9c1e028a8491 1729',
    'ppt/notesSlides/notesSlide2.xml':
      'sha256:7218ccb20e472d2d386915e6f620db4db5996ac9b39f97c22ad2e5eefadd518a 1630',
    'ppt/notesSlides/notesSlide3.xml':
      'sha256:17e468d3e1cdea7d570e8445c9cc1c37869e13a0ce774004568649f5de254623 1633',
    'ppt/notesSlides/notesSlide4.xml':
      'sha256:cf42df3cbd93d63f98681fb564eb932438949f8d67a45b8d3b45079cafec625c 1633',
    'ppt/notesSlides/notesSlide5.xml':
      'sha256:a6eeb55442d2b9073eb96d716c8ef46a840ee074210d7deeb029b0cd4e276860 1633',
    'ppt/notesSlides/notesSlide6.xml':
      'sha256:62d41bd4382ca156c6775a7c4f06bea5befafc18d4a0e6625c70ec846e7b3a6e 1633',
    'ppt/notesSlides/notesSlide7.xml':
      'sha256:f485490f2867364ea187c3ce02cd8821e6b3fa3e4bea2b7008630b307a773999 1633',
    'ppt/notesSlides/notesSlide8.xml':
      'sha256:396f17dbf0daf4694ed17c101fc590d0985d02167b9e03123c2b082427bed632 1630',
    'ppt/notesSlides/notesSlide9.xml':
      'sha256:7ee7862e8ad83391ebb9f9020eac320aee81ee86eff0e9a19426df4f8da824cd 1629',
    'ppt/notesSlides/notesSlide10.xml':
      'sha256:efab89f2bb7c072f47f82ab661f027e7fe38c44e30796fbcf2d0cbfd76c70ae3 1631',
    'ppt/notesSlides/notesSlide11.xml':
      'sha256:83548d7bbb2017411c02e0751b831092280a51f128396f2149d1bae2f888bf18 1630',
    'ppt/notesSlides/notesSlide12.xml':
      'sha256:e5ac85aaf77a8a236d3f36d0eff10acdd79b052e027d1bf2941fe6827f1ef935 1634',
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
      'sha256:2c9d15779aa8e7841773fb5a19c43f086ea5b23f1115468bc9bb9c1e028a8491 1729',
    'ppt/notesSlides/notesSlide2.xml':
      'sha256:7218ccb20e472d2d386915e6f620db4db5996ac9b39f97c22ad2e5eefadd518a 1630',
    'ppt/notesSlides/notesSlide3.xml':
      'sha256:17e468d3e1cdea7d570e8445c9cc1c37869e13a0ce774004568649f5de254623 1633',
    'ppt/notesSlides/notesSlide4.xml':
      'sha256:cf42df3cbd93d63f98681fb564eb932438949f8d67a45b8d3b45079cafec625c 1633',
    'ppt/notesSlides/notesSlide5.xml':
      'sha256:a6eeb55442d2b9073eb96d716c8ef46a840ee074210d7deeb029b0cd4e276860 1633',
    'ppt/notesSlides/notesSlide6.xml':
      'sha256:62d41bd4382ca156c6775a7c4f06bea5befafc18d4a0e6625c70ec846e7b3a6e 1633',
    'ppt/notesSlides/notesSlide7.xml':
      'sha256:f485490f2867364ea187c3ce02cd8821e6b3fa3e4bea2b7008630b307a773999 1633',
    'ppt/notesSlides/notesSlide8.xml':
      'sha256:396f17dbf0daf4694ed17c101fc590d0985d02167b9e03123c2b082427bed632 1630',
    'ppt/notesSlides/notesSlide9.xml':
      'sha256:7ee7862e8ad83391ebb9f9020eac320aee81ee86eff0e9a19426df4f8da824cd 1629',
    'ppt/notesSlides/notesSlide10.xml':
      'sha256:efab89f2bb7c072f47f82ab661f027e7fe38c44e30796fbcf2d0cbfd76c70ae3 1631',
    'ppt/notesSlides/notesSlide11.xml':
      'sha256:83548d7bbb2017411c02e0751b831092280a51f128396f2149d1bae2f888bf18 1630',
    'ppt/notesSlides/notesSlide12.xml':
      'sha256:e5ac85aaf77a8a236d3f36d0eff10acdd79b052e027d1bf2941fe6827f1ef935 1634',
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
