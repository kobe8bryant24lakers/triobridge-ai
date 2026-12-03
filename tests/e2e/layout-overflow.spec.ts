import { expect, test } from '@playwright/test';

// Compares how much text the current slide layouts shrink to fit with the frozen layout from
// before the balanced-layout change, both drawn in the same browser by the harness page.
const HARNESS = '/tests/e2e/fixtures/slide-canvas.html';

interface Measure {
  layout: string;
  deck: string;
  size: string;
  slide: string;
  boxes: number;
  /** The smallest rendered ÷ intended font size per element name; 1 means nothing shrank. */
  worst: Record<string, number>;
}
const smallest = (m: Measure) => Math.min(1, ...Object.values(m.worst));

for (const lang of ['zh', 'en'] as const)
  test(`current slide layouts shrink no more text than before (${lang})`, async ({ page }) => {
    await page.goto(`${HARNESS}?lang=${lang}`);
    await expect(page.locator('[data-layout]').first()).toBeVisible();
    await page.evaluate(() => document.fonts.ready);
    const measures: Measure[] = await page.locator('[data-layout]').evaluateAll((sections) =>
      sections.map((section) => {
        const data = (section as HTMLElement).dataset;
        const names = data.names!.split(',');
        const nodes = [...section.querySelectorAll<HTMLElement>('.slide-canvas-text')];
        if (nodes.length !== names.length) throw Error(`${data.deck} ${data.slide}: box count`);
        const worst: Record<string, number> = {};
        nodes.forEach((node, i) => {
          const ratio = parseFloat(node.style.fontSize) / Number(node.dataset.size);
          worst[names[i]] = Math.min(worst[names[i]] ?? 1, ratio);
        });
        return {
          layout: data.layout!,
          deck: data.deck!,
          size: data.size!,
          slide: data.slide!,
          boxes: nodes.length,
          worst,
        };
      }),
    );
    const where = (m: Measure) => `${m.deck} ${m.size} slide ${m.slide}`;
    for (const m of measures)
      expect(m.boxes, `${m.layout} ${where(m)} has text`).toBeGreaterThan(0);
    const before = new Map(measures.filter((m) => m.layout === 'legacy').map((m) => [where(m), m]));
    const after = measures.filter((m) => m.layout === 'current');
    expect(after.length).toBeGreaterThan(0);
    expect(after.length).toBe(before.size);
    // Titles, content and footers are compared separately, so a roomier title cannot hide a
    // more squeezed list on the same slide.
    const squeezed = after.flatMap((m) =>
      Object.entries(m.worst)
        .filter(([name, ratio]) => ratio < (before.get(where(m))!.worst[name] ?? 1) - 1e-6)
        .map(
          ([name, ratio]) =>
            `${where(m)} ${name}: ${ratio.toFixed(2)} < ${(before.get(where(m))!.worst[name] ?? 1).toFixed(2)}`,
        ),
    );
    expect(squeezed, 'text that shrinks more than before').toEqual([]);
    for (const group of new Set(after.map((m) => `${m.deck} ${m.size}`))) {
      const shrunk = (layout: string) =>
        measures.filter(
          (m) => m.layout === layout && `${m.deck} ${m.size}` === group && smallest(m) < 1 - 1e-6,
        ).length;
      console.log(`${group}: shrunk slides ${shrunk('legacy')} before, ${shrunk('current')} now`);
      expect(shrunk('current'), `${group} shrunk slides`).toBeLessThanOrEqual(shrunk('legacy'));
    }
  });
