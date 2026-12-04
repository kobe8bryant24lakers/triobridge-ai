import { beforeAll, describe, expect, it } from 'vitest';
import { strFromU8, unzipSync, type Unzipped } from 'fflate';
import { DEFAULT_THEME, renderDeck } from '../src/presentation/render';
import { readTemplateArt, type TemplateArt } from '../src/presentation/template-art';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';
import { bytes64, resolvePart } from '../src/presentation/package-xml';
import { setUiLanguage } from '../src/i18n';
import type { DeckContent } from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';
import { templateBytes, type TemplateFixture } from './template-fixture';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const parse = (files: Unzipped, path: string) =>
  new DOMParser().parseFromString(strFromU8(files[path]), 'application/xml');
const rels = (files: Unzipped, part: string) => {
  const path = part.replace(/([^/]*)$/, '_rels/$1.rels');
  return files[path] ? Array.from(parse(files, path).documentElement.children) : [];
};

/** Checks the rules PowerPoint enforces on a package; returns what breaks them. */
export function checkPackage(bytes: Uint8Array): string[] {
  const files = unzipSync(bytes);
  const problems: string[] = [];
  const types = Array.from(parse(files, '[Content_Types].xml').documentElement.children);
  const typeOf = (part: string) =>
    types.find((t) => t.getAttribute('PartName') === '/' + part)?.getAttribute('ContentType') ??
    types
      .find((t) => t.getAttribute('Extension') === part.split('.').pop()!.toLowerCase())
      ?.getAttribute('ContentType');
  for (const part of Object.keys(files)) {
    if (part.endsWith('/')) continue;
    if (!part.endsWith('.rels') && part !== '[Content_Types].xml' && !typeOf(part))
      problems.push(`no content type: ${part}`);
    if (!part.endsWith('.rels')) continue;
    const source = part === '_rels/.rels' ? '' : part.replace(/_rels\/([^/]*)\.rels$/, '$1');
    const ids = new Set<string>();
    for (const r of Array.from(parse(files, part).documentElement.children)) {
      const id = r.getAttribute('Id')!;
      if (ids.has(id)) problems.push(`duplicate id ${id} in ${part}`);
      ids.add(id);
      if (r.getAttribute('TargetMode') === 'External') continue;
      const target = resolvePart(source, r.getAttribute('Target')!);
      if (!files[target]) problems.push(`${part} ${id} -> missing ${target}`);
    }
  }
  // Overrides naming missing parts are tolerated: pptxgenjs writes them for every slide.
  const main = rels(files, '').find((r) => r.getAttribute('Type') === R + '/officeDocument')!;
  const mainPath = resolvePart('', main.getAttribute('Target')!);
  if (!/presentation\.main\+xml$/.test(typeOf(mainPath) ?? ''))
    problems.push(`main part is ${typeOf(mainPath)}`);
  const presentation = parse(files, mainPath);
  const ids = Array.from(presentation.getElementsByTagNameNS('*', 'sldId')).filter(
    (e) => e.localName === 'sldId' && e.parentElement?.localName === 'sldIdLst',
  );
  const seen = new Set<string>();
  for (const entry of ids) {
    const id = Number(entry.getAttribute('id'));
    if (!(id >= 256 && id < 2147483648) || seen.has(String(id))) problems.push(`slide id ${id}`);
    seen.add(String(id));
    const rel = rels(files, mainPath).find(
      (r) => r.getAttribute('Id') === entry.getAttributeNS(R, 'id'),
    );
    const slide = rel && resolvePart(mainPath, rel.getAttribute('Target')!);
    if (!slide || !/slide\+xml$/.test(typeOf(slide) ?? '')) problems.push(`slide entry ${id}`);
    else if (
      rels(files, slide).filter((r) => r.getAttribute('Type') === R + '/slideLayout').length !== 1
    )
      problems.push(`${slide} layouts`);
  }
  const hasNotes = Object.keys(files).some((p) => /^ppt\/notesSlides\/[^/]+\.xml$/.test(p));
  if (hasNotes && !presentation.getElementsByTagNameNS('*', 'notesMasterId').length)
    problems.push('notes without notesMasterIdLst');
  return problems;
}

let art: TemplateArt;
const build = async (template: TemplateArt = art) =>
  bytes64(
    await renderDeck(
      renderDeckFixture,
      renderContext,
      { ...DEFAULT_THEME, frame: template.frame },
      template.size,
      template,
    ),
  );
const readArt = async (options: TemplateFixture) =>
  (await readTemplateArt(new Blob([await templateBytes(options)])))!;

beforeAll(async () => {
  setUiLanguage('zh-CN');
  art = await readArt({ art: true, sample: true });
});

describe('decks built inside a template', () => {
  it('pass the package rules PowerPoint enforces', async () => {
    expect(checkPackage(await build())).toEqual([]);
  });

  it("keep the template's masters, layouts, theme and media byte for byte", async () => {
    const output = unzipSync(await build());
    const template = unzipSync(art.bytes);
    for (const part of Object.keys(template).filter((p) =>
      /^ppt\/(slideMasters|slideLayouts|theme|media)\//.test(p),
    ))
      expect(output[part], part).toEqual(template[part]);
    const all = Object.values(output)
      .map((b) => strFromU8(b))
      .join('');
    expect(all).not.toContain('模板样例备注');
  });

  it('put cover and closing slides on the title slide layout and the rest on Title Only', async () => {
    const output = unzipSync(await build());
    const layouts = Array.from({ length: 12 }, (_, i) => {
      const slide = `ppt/slides/slide${i + 1}.xml`;
      // Only a slide's own chosen background is written; others show the layout's.
      expect(strFromU8(output[slide]).includes('<p:bg>')).toBe(
        Boolean(renderDeckFixture.slides[i].background),
      );
      const rel = rels(output, slide).find((r) => r.getAttribute('Type') === R + '/slideLayout')!;
      return resolvePart(slide, rel.getAttribute('Target')!);
    });
    expect(layouts[0]).toBe(art.layouts.cover);
    expect(layouts[11]).toBe(art.layouts.cover);
    expect(layouts.slice(1, 11).every((l) => l === art.layouts.content)).toBe(true);
    const chart = Object.keys(output).find((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p))!;
    const book = rels(output, chart).find((r) => r.getAttribute('Type') === R + '/package')!;
    expect(output[resolvePart(chart, book.getAttribute('Target')!)]).toBeDefined();
  });

  it('reopen as a working copy with every title and the speaker notes', async () => {
    const snapshot = await new PptxWorkingCopy(await build()).read();
    expect(snapshot.slides.map((s) => s.title)).toEqual(
      renderDeckFixture.slides.map((s) => s.title),
    );
    const notes = strFromU8(unzipSync(await build())['ppt/notesSlides/notesSlide1.xml']);
    expect(notes).toContain('开场');
  });

  it('bring their own notes master to a template without one', async () => {
    const plain = await readArt({ art: true, notesMaster: false });
    const output = await build(plain);
    expect(checkPackage(output)).toEqual([]);
    expect(strFromU8(unzipSync(output)['ppt/presentation.xml'])).toContain('notesMasterIdLst');
  });

  describe('with section slides', () => {
    const deck: DeckContent = {
      title: '分节复盘',
      slides: [
        { title: '季度复盘', layout: 'cover', subtitle: '经营团队', notes: '开场', sources: [] },
        { title: '市场机会', layout: 'section', subtitle: '三个增长点', notes: '', sources: [] },
        {
          title: '新客户增长三成',
          layout: 'bullets',
          bullets: ['华东', '华南'],
          notes: '',
          sources: [],
        },
        { title: '执行计划', layout: 'section', notes: '', sources: [] },
        { title: '谢谢', layout: 'closing', subtitle: '问答', notes: '', sources: [] },
      ],
    };
    const buildDeck = async (template: TemplateArt) =>
      bytes64(
        await renderDeck(
          deck,
          renderContext,
          { ...DEFAULT_THEME, frame: template.frame },
          template.size,
          template,
        ),
      );
    const layoutsOf = (bytes: Uint8Array) => {
      const output = unzipSync(bytes);
      return deck.slides.map((_, i) => {
        const slide = `ppt/slides/slide${i + 1}.xml`;
        const rel = rels(output, slide).find((r) => r.getAttribute('Type') === R + '/slideLayout')!;
        return resolvePart(slide, rel.getAttribute('Target')!);
      });
    };

    it("go on the template's Section Header layout", async () => {
      const template = await readArt({ art: true, section: true });
      const bytes = await buildDeck(template);
      expect(checkPackage(bytes)).toEqual([]);
      const { cover, content, section } = template.layouts;
      expect(layoutsOf(bytes)).toEqual([cover, section, content, section, cover]);
      const snapshot = await new PptxWorkingCopy(bytes).read();
      expect(snapshot.slides.map((s) => s.title)).toEqual(deck.slides.map((s) => s.title));
    });

    it('go on the content layout when the template has no Section Header', async () => {
      const template = await readArt({ art: true });
      const bytes = await buildDeck(template);
      expect(checkPackage(bytes)).toEqual([]);
      const { cover, content } = template.layouts;
      expect(layoutsOf(bytes)).toEqual([cover, content, content, content, cover]);
    });
  });

  it('refuse a slide size that differs from the template', async () => {
    await expect(
      renderDeck(renderDeckFixture, renderContext, DEFAULT_THEME, { width: 720, height: 540 }, art),
    ).rejects.toThrow(/模板/);
  });
});
