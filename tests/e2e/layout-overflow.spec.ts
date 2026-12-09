import { expect, test, type Page } from '@playwright/test';

// Compares how much text the current slide layouts shrink to fit with the frozen layout from
// before the balanced-layout change, both drawn in the same browser by the harness page.
const HARNESS = '/tests/e2e/fixtures/slide-canvas.html';

interface Measure {
  layout: string;
  deck: string;
  size: string;
  slide: string;
  boxes: number;
  /**
   * The most shrink steps any box of each element name took. The canvas shrinks overflowing text
   * in steps of 0.9×; counting steps avoids the rounding of fractional pixel sizes.
   */
  steps: Record<string, number>;
}
const mostSteps = (m: Measure) => Math.max(0, ...Object.values(m.steps));

// Each language runs with the slide fonts and again with a wide font forced on all slide text:
// Latin widths vary by a quarter or more between fonts, and CI's Linux fonts are wide. Verdana is
// on macOS and Windows; elsewhere the wide default sans takes its place.
const runs = [
  { lang: 'zh', font: '' },
  { lang: 'en', font: '' },
  { lang: 'zh', font: 'Verdana' },
  { lang: 'en', font: 'Verdana' },
] as const;

/** Draws the harness in one language (and font) and measures every slide it shows. */
async function measureSlides(page: Page, lang: string, font: string): Promise<Measure[]> {
  if (font)
    await page.addInitScript((family) => {
      // Added once parsing ends, before the harness script draws the slides.
      document.addEventListener('readystatechange', () => {
        if (document.readyState !== 'interactive') return;
        const style = document.createElement('style');
        style.textContent = `.slide-canvas-text, .slide-canvas-text * { font-family: ${family}, sans-serif !important; }`;
        document.head.append(style);
      });
    }, font);
  await page.goto(`${HARNESS}?lang=${lang}`);
  await expect(page.locator('[data-layout]').first()).toBeVisible();
  await page.evaluate(() => document.fonts.ready);
  return page.locator('[data-layout]').evaluateAll((sections) =>
    sections.map((section) => {
      const data = (section as HTMLElement).dataset;
      const names = data.names!.split(',');
      const nodes = [...section.querySelectorAll<HTMLElement>('.slide-canvas-text')];
      if (nodes.length !== names.length) throw Error(`${data.deck} ${data.slide}: box count`);
      const steps: Record<string, number> = {};
      nodes.forEach((node, i) => {
        const ratio = parseFloat(node.style.fontSize) / Number(node.dataset.size);
        const taken = Math.round(Math.log(ratio) / Math.log(0.9));
        steps[names[i]] = Math.max(steps[names[i]] ?? 0, taken);
      });
      return {
        layout: data.layout!,
        deck: data.deck!,
        size: data.size!,
        slide: data.slide!,
        boxes: nodes.length,
        steps,
      };
    }),
  );
}
const where = (m: Measure) => `${m.deck} ${m.size} slide ${m.slide}`;

for (const { lang, font } of runs)
  test(`current slide layouts shrink no more text than before (${lang}${font && `, ${font}`})`, async ({
    page,
  }) => {
    const measures = await measureSlides(page, lang, font);
    for (const m of measures)
      expect(m.boxes, `${m.layout} ${where(m)} has text`).toBeGreaterThan(0);
    const before = new Map(measures.filter((m) => m.layout === 'legacy').map((m) => [where(m), m]));
    const after = measures.filter((m) => m.layout === 'current');
    expect(after.length).toBeGreaterThan(0);
    expect(after.length).toBe(before.size);
    // Titles, content and footers are compared separately, so a roomier title cannot hide a
    // more squeezed list on the same slide.
    const squeezed = after.flatMap((m) =>
      Object.entries(m.steps)
        .filter(([name, taken]) => taken > (before.get(where(m))!.steps[name] ?? 0))
        .map(
          ([name, taken]) =>
            `${where(m)} ${name}: ${taken} shrink steps, ${before.get(where(m))!.steps[name] ?? 0} before`,
        ),
    );
    expect(squeezed, 'text that shrinks more than before').toEqual([]);
    for (const group of new Set(after.map((m) => `${m.deck} ${m.size}`))) {
      const shrunk = (layout: string) =>
        measures.filter(
          (m) => m.layout === layout && `${m.deck} ${m.size}` === group && mostSteps(m) > 0,
        ).length;
      console.log(`${group}: shrunk slides ${shrunk('legacy')} before, ${shrunk('current')} now`);
      expect(shrunk('current'), `${group} shrunk slides`).toBeLessThanOrEqual(shrunk('legacy'));
    }
  });

// The new slide types have no earlier layout to compare with: at their parse limits, none of
// their text may shrink to fit.
for (const { lang, font } of runs)
  test(`new slide types fit without shrinking (${lang}${font && `, ${font}`})`, async ({
    page,
  }) => {
    const measures = (await measureSlides(page, lang, font)).filter((m) => m.layout === 'new');
    expect(measures.length).toBeGreaterThan(0);
    const shrunk = measures.flatMap((m) =>
      Object.entries(m.steps)
        .filter(([, taken]) => taken > 0)
        .map(([name, taken]) => `${where(m)} ${name}: ${taken} shrink steps`),
    );
    expect(shrunk, 'new slide types whose text shrinks').toEqual([]);
  });

// Two-column headings at their 32-character limit get boxes tall enough for their lines: they
// never shrink, even beside full lists, and with short lists nothing on the slide does.
for (const { lang, font } of runs)
  test(`two-column headings at their limit fit without shrinking (${lang}${font && `, ${font}`})`, async ({
    page,
  }) => {
    const measures = (await measureSlides(page, lang, font)).filter((m) => m.layout === 'fit');
    expect(measures.length).toBeGreaterThan(0);
    expect(measures.filter((m) => 'Column heading' in m.steps)).toHaveLength(measures.length);
    expect(measures.some((m) => m.deck.startsWith('fit-full'))).toBe(true);
    const shrunk = measures.flatMap((m) =>
      Object.entries(m.steps)
        .filter(
          ([name, taken]) =>
            taken > 0 && (name === 'Column heading' || !m.deck.startsWith('fit-full')),
        )
        .map(([name, taken]) => `${where(m)} ${name}: ${taken} shrink steps`),
    );
    expect(shrunk, 'two-column slides whose text shrinks').toEqual([]);
  });
