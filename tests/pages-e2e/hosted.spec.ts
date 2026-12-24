import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';

for (const [path, lang] of [
  ['', 'en'],
  ['zh-CN.html', 'zh-CN'],
]) {
  test(`${lang} publishes four desktop packages and the two installation paths`, async ({
    page,
  }) => {
    await page.goto(path);
    await expect(page.locator('html')).toHaveAttribute('lang', lang);
    const install = page.locator('#install');
    for (const name of ['Windows-x64', 'Windows-arm64', 'Mac-x64', 'Mac-arm64']) {
      await expect(install.locator('a[href$="TrioBridge-AI-' + name + '.zip"]')).toHaveCount(1);
    }
    await expect(install).toContainText('Install.cmd');
    await expect(install).toContainText('Install.command');
    for (const platform of ['Windows', 'Mac']) {
      const card = install.getByRole('article', { name: platform, exact: true });
      const instructions = card.locator('details p').first();
      await expect(instructions).toBeHidden();
      await card.locator('summary').press('Enter');
      await expect(instructions).toBeVisible();
    }
    await expect(page.locator('a[href*="/app/"], a[href$=".xml"], a[href*="-Local-"]')).toHaveCount(
      0,
    );
    await expect(page.locator('#guide')).toContainText('127.0.0.1:8001/v1');
  });
  test(`${lang} downloads the guide in the page language`, async ({ page }) => {
    await page.goto(path);
    const filename = `TrioBridge-AI-User-Guide-${lang}.pptx`;
    const link = page.locator('#guide a[download]');
    await expect(link).toHaveAttribute('href', `./assets/${filename}`);
    const pendingDownload = page.waitForEvent('download');
    await link.click();
    const download = await pendingDownload;
    expect(download.suggestedFilename()).toBe(filename);
    const file = await download.path();
    if (!file) throw new Error('The guide download did not complete.');
    const cover = 'ppt/slides/slide1.xml';
    const archive = unzipSync(await readFile(file), { filter: (entry) => entry.name === cover });
    expect(strFromU8(archive[cover])).toMatch(lang === 'en' ? /user guide/i : /使用指南/);
  });
  test(`${lang} keeps downloads and language links usable at phone and desktop widths`, async ({
    page,
  }) => {
    await page.goto(path);
    for (const width of [360, 768, 1280]) {
      await page.setViewportSize({ width, height: 900 });
      await expect(page.locator('.primary-nav')).toBeVisible();
      for (const name of ['English', '中文'])
        await expect(
          page.locator('.language-switch').getByRole('link', { name, exact: true }),
        ).toBeInViewport();
      expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(
        true,
      );
    }
  });
}
test('publishes only the public site, with no hosted application, manifest, installer or private docs', async ({
  request,
}) => {
  for (const path of [
    '',
    'zh-CN.html',
    'site.css',
    'assets/icon.svg',
    'assets/workbench.webp',
    'assets/workbench-en.webp',
    'assets/fonts/display-latin.woff2',
    'assets/fonts/OFL-Source-Serif-4.txt',
  ])
    expect((await request.get(path)).status()).toBe(200);
  for (const path of [
    'app/',
    'manifest.xml',
    'install/TrioBridge-AI-Mac.zip',
    'LOCAL-MODELS.md',
    'TESTING.md',
    '.env',
  ])
    expect((await request.get(path)).status()).toBe(404);
});
for (const path of ['', 'zh-CN.html']) {
  const page_ = path || 'the English page';
  test(`the arches stand on one line, and swipe on a phone, on ${page_}`, async ({ page }) => {
    await page.emulateMedia({ reducedMotion: 'reduce' });
    await page.goto(path);
    const arcade = page.locator('.arcade');
    for (const width of [1440, 1024, 820, 390]) {
      await page.setViewportSize({ width, height: 900 });
      const feet = await arcade
        .locator('.arch')
        .evaluateAll((arches) => arches.map((arch) => arch.getBoundingClientRect().bottom));
      expect(feet).toHaveLength(3);
      expect(Math.max(...feet) - Math.min(...feet), `at ${width}`).toBeLessThan(0.5);
      await expect(arcade).toHaveCSS('overflow-x', width > 900 ? 'visible' : 'auto');
      expect(await page.evaluate(() => document.documentElement.scrollWidth - innerWidth)).toBe(0);
    }
    // The last arch, and what reaches past it, can be swiped fully into view, and nothing is after.
    await arcade.evaluate((strip) => strip.scrollTo({ left: strip.scrollWidth, behavior: 'auto' }));
    const margins = await arcade
      .locator('.piece')
      .last()
      .evaluate((piece) => {
        const { left, right } = piece.getBoundingClientRect();
        return [left, innerWidth - right];
      });
    for (const margin of margins) expect(margin).toBeGreaterThanOrEqual(0);
    expect(margins[1]).toBeLessThan(40);
  });
  test(`the arches draw themselves once and leave everything in place on ${page_}`, async ({
    page,
  }) => {
    await page.emulateMedia({ reducedMotion: 'no-preference' });
    await page.goto(path);
    const running = await page.evaluate(async () => {
      const all = document.getAnimations();
      for (const animation of all) animation.finish();
      await new Promise(requestAnimationFrame);
      return [all.length, document.getAnimations().length];
    });
    expect(running[0]).toBeGreaterThan(8);
    expect(running[1]).toBe(0);
    for (const part of await page.locator('.piece, .inside').all())
      await expect(part).toHaveCSS('opacity', '1');
    for (const line of await page.locator('.rim path').all())
      await expect(line).toHaveCSS('stroke-dashoffset', '0px');
    await page.emulateMedia({ reducedMotion: 'reduce' });
    await page.reload();
    expect(await page.evaluate(() => document.getAnimations().length)).toBe(0);
  });
  test(`${page_} loads nothing from elsewhere, and every picture`, async ({ page, baseURL }) => {
    const elsewhere: string[] = [];
    const failed: string[] = [];
    page.on('request', (request) => {
      if (!request.url().startsWith(baseURL!)) elsewhere.push(request.url());
    });
    page.on('response', (response) => {
      if (!response.ok()) failed.push(response.url());
    });
    await page.goto(path);
    for (const picture of await page.locator('img').all()) {
      await picture.scrollIntoViewIfNeeded();
      await expect
        .poll(() => picture.evaluate((node: HTMLImageElement) => node.naturalWidth))
        .toBeGreaterThan(0);
    }
    expect(await page.evaluate(() => document.fonts.check("40px 'TrioBridge Display'"))).toBe(true);
    expect(elsewhere).toEqual([]);
    expect(failed).toEqual([]);
  });
}
test.describe('without JavaScript', () => {
  test.use({ javaScriptEnabled: false });
  for (const path of ['', 'zh-CN.html']) {
    test(`each arch leads to its chapter on ${path || 'the English page'}`, async ({ page }) => {
      await page.emulateMedia({ reducedMotion: 'reduce' });
      for (const [app, name] of [
        ['word', 'Word'],
        ['excel', 'Excel'],
        ['powerpoint', 'PowerPoint'],
      ]) {
        await page.goto(path);
        await page.locator('.arcade').getByRole('link', { name }).click();
        await expect(page).toHaveURL(new RegExp(`#${app}$`));
        await expect(page.locator(`#${app}`).getByRole('heading', { name })).toBeInViewport();
      }
    });
  }

  test('both languages link to downloads', async ({ page }) => {
    await page.goto('');
    await page.locator('.language-switch').getByRole('link', { name: '中文' }).click();
    await page.locator('.hero').getByRole('link', { name: '下载并安装' }).click();
    await expect(page.locator('#install a').first()).toBeVisible();
  });
});
