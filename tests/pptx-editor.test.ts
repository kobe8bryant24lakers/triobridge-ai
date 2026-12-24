import { describe, expect, it } from 'vitest';
import Pptx from 'pptxgenjs';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';
import {
  A,
  C,
  P,
  R,
  X,
  OfficePackage,
  unpack,
  bytes64,
  element,
  nodes,
} from '../src/presentation/package-xml';
import {
  localBackgroundRequest,
  applyRecipe,
  sampleStyle,
  slideIssues,
} from '../src/presentation/slide-tools';
import { mergeProposals } from '../src/presentation/page-edits';
import { renderDeck, DEFAULT_THEME } from '../src/presentation/render';
import type { ChartData, PageEdit } from '../src/presentation/types';
const data: ChartData = {
  categories: ['East', 'West', 'South'],
  series: [
    { name: 'Results', values: [0, null, 0.25] },
    { name: 'Target', values: [1, 2, 4] },
  ],
};
async function fixture(n = 2) {
  const deck = new Pptx();
  deck.layout = 'LAYOUT_WIDE';
  for (let i = 0; i < n; i++) {
    const slide = deck.addSlide();
    slide.addText('Q3 ' + (i + 1), {
      x: 1,
      y: 0.2,
      w: 8,
      h: 0.7,
      objectName: 'Title',
      color: '18324A',
      fontSize: 30,
    });
    slide.addText('Q3 overview.\nMore detail.', {
      x: 1,
      y: 1,
      w: 4,
      h: 1.5,
      objectName: 'Body',
      fontFace: 'Arial',
      fontSize: 18,
      color: 'FFFFFF',
    });
    if (i === 0)
      slide.addChart(
        deck.ChartType.bar,
        [{ name: 'Original', labels: ['A', 'B'], values: [1, 2] }],
        { x: 1, y: 3, w: 5, h: 3, valAxisLabelFormatCode: '0.0%' },
      );
  }
  return bytes64((await deck.write({ outputType: 'base64' })) as string);
}
async function readBlob(b: Blob) {
  return new Uint8Array(await b.arrayBuffer());
}
describe('native PPTX working copy', () => {
  it('reopens twenty slides with one exception, preserving original shape and chart parts', async () => {
    const original = await fixture(20),
      copy = new PptxWorkingCopy(original),
      snap = await copy.read();
    const plan = localBackgroundRequest('把整份PPT背景改为米白色，但第5页改为深蓝色', snap)!;
    expect(plan.actions).toHaveLength(20);
    await copy.apply(snap, plan);
    const saved = await readBlob(await copy.backup()),
      pkg = new OfficePackage(unpack(saved)),
      before = new OfficePackage(unpack(original));
    const now = await new PptxWorkingCopy(saved).read();
    expect(now.slides.map((s) => s.background)).toEqual(
      snap.slides.map((_, i) => ({ kind: 'solid', color: i === 4 ? '#17365D' : '#F5F1E8' })),
    );
    expect(now.slides.map((s) => s.shapes)).toEqual(snap.slides.map((s) => s.shapes));
    expect(pkg.files['ppt/charts/chart1.xml']).toEqual(before.files['ppt/charts/chart1.xml']);
    await expect(copy.apply(snap, plan)).rejects.toThrow();
  });
  it('combines recipe, chart refresh, scoped style matching, native gradient and insertion/split', async () => {
    const original = await fixture(),
      copy = new PptxWorkingCopy(original),
      snap = await copy.read(),
      [a, b] = snap.slides;
    const chart = a.shapes.find((s) => s.chart)!,
      body = b.shapes.find((s) => s.role === 'body')!;
    expect(chart.chart!.data.categories).toEqual(['A', 'B']);
    const recipe = applyRecipe(
      {
        name: 'Report',
        fill: { kind: 'gradient', from: '#17365D', to: '#6098B0' },
        titleColor: '#FFFFFF',
        find: 'Q3',
        replacement: 'Q4',
      },
      snap,
      [a],
    );
    const style = sampleStyle(snap, a, [b], {
      background: false,
      title: true,
      body: true,
      geometry: true,
      alignment: true,
    });
    const actions: PageEdit[] = [
      { kind: 'chart', slideId: a.id, shapeId: chart.id, data },
      {
        kind: 'insert',
        slideId: a.id,
        title: 'Follow-up',
        body: 'Forecast',
        chart: { kind: 'line', unit: '%', data },
      },
      {
        kind: 'split',
        slideId: b.id,
        shapeId: body.id,
        at: body.text!.indexOf('\n'),
        title: 'Details',
      },
    ];
    await copy.apply(
      snap,
      mergeProposals(mergeProposals(recipe, style), {
        summary: 'Refresh and split',
        changes: [],
        actions,
      }),
    );
    const bytes = await readBlob(await copy.backup()),
      now = await new PptxWorkingCopy(bytes).read(),
      pkg = new OfficePackage(unpack(bytes));
    expect(now.slides.map((s) => s.title)).toEqual(['Q4 1', 'Follow-up', 'Q3 2', 'Details']);
    expect(now.slides[0].shapes.find((s) => s.id === chart.id)).toMatchObject({
      left: chart.left,
      width: chart.width,
      chart: { data },
    });
    expect(now.slides[1].background).toEqual(now.slides[0].background);
    expect(now.slides[1].shapes.find((s) => s.chart)?.chart?.data).toEqual(data);
    expect(now.slides[2].shapes.find((s) => s.id === body.id)?.text).toBe('Q3 overview.');
    expect(now.slides[3].shapes.find((s) => s.id === body.id)?.text).toBe('More detail.');
    const firstPath = 'ppt/slides/slide1.xml',
      chartPath = pkg.target(
        firstPath,
        nodes(pkg.doc(firstPath), C, 'chart')[0].getAttributeNS(R, 'id'),
      )!,
      cd = pkg.doc(chartPath);
    expect(nodes(cd, C, 'numFmt').some((e) => e.getAttribute('formatCode') === '0.0%')).toBe(true);
    const embedded = pkg.target(
      chartPath,
      nodes(cd, C, 'externalData')[0].getAttributeNS(R, 'id'),
    )!;
    const sheet = new OfficePackage(unpack(pkg.files[embedded])).doc('xl/worksheets/sheet1.xml');
    const cells = Object.fromEntries(
      nodes(sheet, X, 'c').map((c) => [c.getAttribute('r'), c.textContent]),
    );
    expect(cells).toMatchObject({
      A2: 'East',
      B1: 'Results',
      B2: '0',
      B3: '',
      B4: '0.25',
      C3: '2',
    });
  });
  it('isolates shared chart and workbook parts before refreshing one slide', async () => {
    const pkg = new OfficePackage(unpack(await fixture())),
      one = 'ppt/slides/slide1.xml',
      two = 'ppt/slides/slide2.xml';
    const sourceFrame = nodes(pkg.doc(one), P, 'graphicFrame')[0],
      chartPath = pkg.target(one, nodes(sourceFrame, C, 'chart')[0].getAttributeNS(R, 'id'))!;
    const doc = pkg.edit(two),
      frame = doc.importNode(sourceFrame, true);
    nodes(frame, C, 'chart')[0].setAttributeNS(R, 'r:id', pkg.relate(two, chartPath, R + '/chart'));
    nodes(doc, P, 'spTree')[0].append(frame);
    const copy = new PptxWorkingCopy(pkg.pack()),
      before = await copy.read(),
      [first, second] = before.slides;
    const original = second.shapes.find((s) => s.chart)!;
    await copy.apply(before, {
      summary: 'Refresh only slide one',
      changes: [],
      actions: [
        { kind: 'chart', slideId: first.id, shapeId: first.shapes.find((s) => s.chart)!.id, data },
      ],
    });
    const after = await copy.read();
    expect(after.slides[0].shapes.find((s) => s.chart)?.chart?.data).toEqual(data);
    expect(after.slides[1].shapes.find((s) => s.chart)?.chart?.data).toEqual(original.chart!.data);
    const saved = new OfficePackage(unpack(await readBlob(await copy.backup()))),
      origWorkbook = pkg.target(
        chartPath,
        nodes(pkg.doc(chartPath), C, 'externalData')[0].getAttributeNS(R, 'id'),
      )!;
    expect(saved.files[chartPath]).toEqual(pkg.files[chartPath]);
    expect(saved.files[origWorkbook]).toEqual(pkg.files[origWorkbook]);
  });
  it('uses local background images, copies the original background, restores the master and reads comments', async () => {
    const picture =
      'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+j4hoAAAAASUVORK5CYII=';
    const ctx = {
      materials: [
        {
          id: 'pic',
          kind: 'image' as const,
          name: 'image.png',
          text: '',
          tables: [],
          image: { data: picture, modelData: picture, width: 1, height: 1 },
        },
      ],
      includeImages: false,
    };
    const base = await renderDeck(
      {
        title: 'Report',
        slides: [
          { title: 'First', layout: 'cover', sources: [], notes: '' },
          {
            title: 'Second',
            layout: 'closing',
            sources: [],
            notes: '',
            background: { kind: 'solid', color: '#FAFAFA' },
          },
        ],
      },
      ctx,
      { ...DEFAULT_THEME, fill: { kind: 'image', imageId: 'pic', transparency: 38 } },
    );
    const raw = new OfficePackage(unpack(bytes64(base))),
      comment = 'ppt/comments/comment1.xml',
      path = 'ppt/slides/slide1.xml';
    const doc = document.implementation.createDocument(P, 'p:cmLst'),
      c = element(doc, P, 'p:cm'),
      tx = element(doc, P, 'p:text');
    tx.textContent = 'Shorten the title';
    c.setAttribute('authorId', '0');
    c.setAttribute('idx', '1');
    c.setAttribute('dt', '2026-01-01T12:00:00Z');
    c.append(element(doc, P, 'p:pos', { x: 100, y: 100 }), tx);
    const authorPath = 'ppt/commentAuthors.xml',
      authors = document.implementation.createDocument(P, 'p:cmAuthorLst');
    authors.documentElement.append(
      element(authors, P, 'p:cmAuthor', {
        id: 0,
        name: 'Reviewer',
        initials: 'QA',
        lastIdx: 1,
        clrIdx: 0,
      }),
    );
    raw.saveDoc(authorPath, authors);
    raw.relate('ppt/presentation.xml', authorPath, R + '/commentAuthors');
    raw.type(
      authorPath,
      'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml',
    );
    doc.documentElement.append(c);
    raw.saveDoc(comment, doc);
    raw.relate(path, comment, R + '/comments');
    raw.type(comment, 'application/vnd.openxmlformats-officedocument.presentationml.comments+xml');
    const copy = new PptxWorkingCopy(raw.pack()),
      snap = await copy.read(),
      [first, second] = snap.slides;
    expect(slideIssues(snap).map((i) => i.message)).toContain('Shorten the title');
    expect(first.background).toMatchObject({ kind: 'image', transparency: 38 });
    await copy.apply(snap, {
      summary: 'Copy original',
      changes: [],
      actions: [
        { kind: 'background', slideId: first.id, fill: { kind: 'master' } },
        { kind: 'background', slideId: second.id, fill: { kind: 'reference', sourceId: first.id } },
      ],
    });
    const next = await copy.read();
    expect(next.slides[0].background).toEqual({ kind: 'master' });
    expect(next.slides[0].effectiveBackground).toEqual(first.effectiveBackground);
    expect(next.slides[1].background).toEqual(first.background);
    const saved = new OfficePackage(unpack(await readBlob(await copy.backup())));
    expect(nodes(saved.doc('ppt/slides/slide2.xml'), A, 'alphaModFix')[0].getAttribute('amt')).toBe(
      '62000',
    );
  });
});

describe('fills and outlines in a working copy', () => {
  const shapeXml = (id: number, name: string, properties: string, style = '') =>
    `<p:sp xmlns:p="${P}" xmlns:a="${A}"><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${properties}</p:spPr>${style}<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;
  const styled = (fill: number, line: number) =>
    `<p:style><a:lnRef idx="${line}"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="${fill}"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>`;
  async function withShapes(...shapes: string[]) {
    const pkg = new OfficePackage(unpack(await fixture(1)));
    const path = 'ppt/slides/slide1.xml';
    const doc = pkg.edit(path);
    const tree = nodes(doc, P, 'spTree')[0];
    for (const xml of shapes)
      tree.append(
        doc.importNode(new DOMParser().parseFromString(xml, 'text/xml').documentElement, true),
      );
    return pkg.pack();
  }

  it('reads the object’s own, then its style, and none for a plain text box', async () => {
    const copy = new PptxWorkingCopy(
      await withShapes(
        shapeXml(
          20,
          'Own',
          '<a:solidFill><a:srgbClr val="2447a8"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>',
        ),
        shapeXml(21, 'Empty', '<a:noFill/><a:ln><a:noFill/></a:ln>'),
        shapeXml(
          22,
          'Gradient',
          '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill>',
        ),
        shapeXml(23, 'Styled', '', styled(1, 2)),
        shapeXml(24, 'Unstyled', '', styled(0, 0)),
        shapeXml(
          25,
          'Tinted',
          '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr></a:solidFill>',
        ),
        shapeXml(26, 'Text only', ''),
      ),
    );
    const [slide] = (await copy.read()).slides;
    const colors = Object.fromEntries(slide.shapes.map((s) => [s.name, [s.fill, s.line]]));
    expect(colors).toMatchObject({
      Own: ['#2447A8', '#FF0000'],
      Empty: ['none', 'none'],
      Gradient: [null, 'none'],
      Unstyled: ['none', 'none'],
      Tinted: [null, 'none'],
      'Text only': ['none', 'none'],
    });
    // The theme's accents, whichever they are.
    for (const color of colors.Styled) expect(color).toMatch(/^#[0-9A-F]{6}$/);
    const chart = slide.shapes.find((s) => s.chart)!;
    expect('fill' in chart || 'line' in chart).toBe(false);
  });

  it('writes them where the format has them, and keeps the rest of the shape', async () => {
    const copy = new PptxWorkingCopy(
      await withShapes(
        shapeXml(
          20,
          'Own',
          '<a:gradFill><a:gsLst/></a:gradFill><a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln><a:effectLst/>',
        ),
        shapeXml(21, 'Styled', '<a:effectLst/>', styled(1, 1)),
      ),
    );
    const snap = await copy.read();
    const slideId = snap.slides[0].id;
    const { snapshot } = await copy.apply(snap, {
      summary: '改颜色',
      changes: [
        { slideId, shapeId: '20', fillColor: '#2447A8', lineColor: '#112233' },
        { slideId, shapeId: '21', fillColor: 'none', lineColor: '#112233' },
      ],
    });
    const colors = snapshot.slides[0].shapes.filter(({ id }) => ['20', '21'].includes(id));
    expect(colors.map((s) => [s.fill, s.line])).toEqual([
      ['#2447A8', '#112233'],
      ['none', '#112233'],
    ]);
    const pkg = new OfficePackage(unpack(await readBlob(await copy.backup())));
    const own = nodes(pkg.doc('ppt/slides/slide1.xml'), P, 'sp').slice(-2);
    const order = own.map((sp) =>
      Array.from(nodes(sp, P, 'spPr')[0].children).map((c) => c.localName),
    );
    expect(order).toEqual([
      ['xfrm', 'prstGeom', 'solidFill', 'ln', 'effectLst'],
      ['xfrm', 'prstGeom', 'noFill', 'ln', 'effectLst'],
    ]);
    const line = nodes(own[0], A, 'ln')[0];
    expect(line.getAttribute('w')).toBe('38100');
    expect(Array.from(line.children).map((c) => c.localName)).toEqual(['solidFill', 'prstDash']);
  });
});
