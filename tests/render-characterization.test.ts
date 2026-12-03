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

beforeAll(() => setUiLanguage('zh-CN'));

describe('exported PPTX', () => {
  it('stays byte-for-byte the same for every layout, arrangement, size and theme', async () => {
    const result: Record<string, Record<string, string>> = {};
    for (const [name, { theme, size }] of Object.entries(renderConfigs)) {
      const first = files(await renderDeck(renderDeckFixture, renderContext, theme, size));
      const second = files(await renderDeck(renderDeckFixture, renderContext, theme, size));
      expect(second).toEqual(first);
      if (process.env.DUMP_RENDER)
        for (const [path, xml] of Object.entries(first)) {
          const target = join(process.env.DUMP_RENDER, name, path);
          mkdirSync(dirname(target), { recursive: true });
          writeFileSync(target, xml);
        }
      result[name] = Object.fromEntries(
        Object.entries(first).map(([path, xml]) => [path, fingerprint(xml)]),
      );
    }
    expect(Object.keys(result.wide).filter((p) => p.startsWith('ppt/slides/'))).toHaveLength(12);
    expect(result).toMatchSnapshot();
  });
});
