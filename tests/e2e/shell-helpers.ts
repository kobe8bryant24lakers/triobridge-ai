// Navigation helpers for end-to-end tests. From 960px the header is a top bar with page
// buttons; below it, pages and apps sit in a menu.
import { expect, type Locator, type Page } from '@playwright/test';

export const isWide = (page: Page) => (page.viewportSize()?.width ?? 1280) >= 960;

export async function openOverflow(page: Page): Promise<void> {
  await page.getByRole('button', { name: /^(更多选项|More options)$/ }).click();
}

/** Opens a page by its full name (模型设置, 使用指南). */
export async function openPage(page: Page, name: string): Promise<void> {
  if (isWide(page)) {
    await page.getByRole('button', { name, exact: true }).click();
    return;
  }
  await openOverflow(page);
  await page.getByRole('menuitem', { name, exact: true }).click();
}

/**
 * The demo of a Word that can't give its whole document. It has single actions, each with a card
 * for its result.
 */
export const OLDER_WORD = '/?demo-host=word&demo-office=older';
/** The same inside Office. */
export const OLDER_PANE = '/tests/e2e/fixtures/office-pane.html?host=word&office=older';

/** Switches the browser demo to Word, Excel or PowerPoint. */
export async function chooseApp(page: Page, name: string): Promise<void> {
  if (isWide(page)) {
    await page.getByRole('button', { name, exact: true }).click();
    return;
  }
  await openOverflow(page);
  await page.getByRole('menuitemradio', { name, exact: true }).click();
}

/** Opens the box's "+" menu and chooses one of its items, such as 粘贴文字. */
export async function openPlus(page: Page, name: string): Promise<void> {
  await page.getByRole('button', { name: /^(添加内容|Add content)$/ }).click();
  await page.getByRole('menuitem', { name, exact: true }).click();
}

/** Draws the interface in Verdana: as wide as Linux's DejaVu Sans, so a fit holds on CI too. */
export const useWideFont = (page: Page) =>
  page.addStyleTag({
    content: '* { font-family: Verdana, "DejaVu Sans", sans-serif !important; }',
  });

/**
 * Draws the interface in Arial, or Liberation Sans with the same widths on Linux: about as wide
 * as Office's own fonts, for a check that ordinary labels fit.
 */
export const useOfficeWidths = (page: Page) =>
  page.addStyleTag({
    content: '* { font-family: Arial, "Liberation Sans", sans-serif !important; }',
  });

/**
 * PowerPoint: opens More tools from the box's "+" menu, unless it is open already, and shows
 * one of its pages: 页面工具, 工作副本 or 图表工具.
 */
export async function openMoreTools(page: Page, name: string): Promise<void> {
  const tools = page.getByRole('region', { name: /^(更多工具|More tools)$/ });
  if (!(await tools.isVisible())) {
    await page.getByRole('button', { name: /^(添加内容|Add content)$/ }).click();
    await page.getByRole('menuitem', { name: /^(更多工具…|More tools…)$/ }).click();
  }
  await tools.getByRole('radio', { name, exact: true }).click();
}

/** PowerPoint: expects More tools to show the given page. */
export async function expectMoreTools(page: Page, name: string): Promise<void> {
  await expect(
    page
      .getByRole('region', { name: /^(更多工具|More tools)$/ })
      .getByRole('radio', { name, exact: true }),
  ).toHaveAttribute('aria-checked', 'true');
}

/** Sets the interface language before the page loads. */
export async function useLanguage(page: Page, language: 'zh-CN' | 'en'): Promise<void> {
  await page.addInitScript(
    (value) => localStorage.setItem('triobridge.ui-language.v1', value),
    language,
  );
}

/** Settings: chooses a model service from the list, such as DeepSeek or 其他兼容服务. */
export async function chooseService(page: Page, name: string | RegExp): Promise<void> {
  await page.getByRole('radio', { name, exact: true }).click();
}

/** Settings: opens 高级设置, unless it is open already. */
export async function openAdvanced(page: Page): Promise<void> {
  const toggle = page.getByRole('button', { name: /^(高级设置|Advanced settings)$/ });
  if ((await toggle.getAttribute('aria-expanded')) !== 'true') await toggle.click();
}

/** Saves one local model profile whose chat completions always return `answer`. */
export async function useTestModel(
  page: Page,
  answer: string,
  name = '合成测试模型',
  model = 'test',
  timeoutSeconds = 5,
): Promise<void> {
  await page.addInitScript(
    (profiles) => localStorage.setItem('triobridge.profiles.v1', profiles),
    JSON.stringify({
      version: 1,
      activeId: 'test',
      profiles: [
        {
          id: 'test',
          name,
          baseUrl: 'https://example.test/v1',
          model,
          apiKey: '',
          rememberKey: false,
          timeoutSeconds,
        },
      ],
    }),
  );
  await page.route('https://example.test/v1/chat/completions', (route) =>
    route.fulfill({
      status: 200,
      contentType: 'application/json',
      body: JSON.stringify({ choices: [{ message: { content: answer } }] }),
    }),
  );
}

export const requestBox = (page: Page) =>
  page.getByRole('textbox', { name: /^(输入要求|Your request)$/ });

/** Types a request in Word or Excel's box and sends it with Enter. */
export async function send(page: Page, text: string): Promise<void> {
  await requestBox(page).fill(text);
  await requestBox(page).press('Enter');
}

/** Clicks one of Word or Excel's starters, such as 改写润色 or 写报告…. */
export async function startWith(page: Page, label: string): Promise<void> {
  await page.getByRole('button', { name: label, exact: true }).click();
}

/** Chooses what the next Send runs from the box's action menu: 自动, 修改结果 or a task. */
export async function chooseAction(page: Page, label: string | RegExp): Promise<void> {
  await page.getByRole('button', { name: /^(操作：|Action: )/ }).click();
  await page.getByRole('menuitemradio', { name: label, exact: true }).click();
}

/** Chooses a tool from the box's "+" menu, such as 做一份 PPT, for the next Send. */
export async function pickTool(page: Page, label: string): Promise<void> {
  await page.getByRole('button', { name: /^(添加内容|Add content)$/ }).click();
  await page.getByRole('menuitem', { name: new RegExp(`^(${label})…?$`) }).click();
}

/** Excel: asks for a formula for the selected cell, which has a card of its own. */
export async function askFormula(page: Page, words: string): Promise<void> {
  await pickTool(page, '写公式|Formula');
  await send(page, words);
}
/** Excel: asks for a table on a new sheet, which is reviewed in a card before it is made. */
export async function askTable(page: Page, words: string): Promise<void> {
  await pickTool(page, '新建表格|Create a table');
  await send(page, words);
}

/** The plan's main button, which counts its slides: 按规划生成 8 页. */
export const BUILD = /^(按规划生成 \d+ 页|Build \d+ slides)$/;

/** Opens a slide's row in a plan, to its fields. */
export async function openPlanSlide(plan: Locator, n: number): Promise<void> {
  await plan.getByRole('button', { name: new RegExp(`^(第 ${n} 页|Slide ${n}) `) }).click();
}

/** PowerPoint: sends a deck request from the box and waits for its plan card. */
export async function planDeck(page: Page, words: string) {
  await pickTool(page, '做一份 PPT|Make a deck');
  await send(page, words);
  const plan = page.getByRole('region', { name: /^(页面规划|Slide plan)$/ });
  await expect(plan.getByRole('button', { name: BUILD })).toBeEnabled();
  return plan;
}

/** A slide's thumbnail in a deck's card, which shows the slide. */
export const thumbnail = (deck: Locator, n: number) =>
  deck.getByRole('button', { name: new RegExp(`^(第 ${n} 页：|Slide ${n}: )`) });

/** PowerPoint: plans and builds a deck from the box, and returns the deck's card. */
export async function buildDeck(page: Page, words: string) {
  const plan = await planDeck(page, words);
  await plan.getByRole('button', { name: BUILD }).click();
  const deck = page.getByRole('region', { name: /^(演示稿|Deck)$/ });
  await expect(thumbnail(deck, 1)).toBeVisible();
  return deck;
}

/**
 * Visible text whose contrast against its nearest opaque background is below AA, once colours
 * have stopped changing: a button that has just become usable fades in over 120ms. One inside
 * closed details never runs its fade, so the wait has an end.
 */
export async function lowContrast(page: Page) {
  await page.evaluate(async () => {
    // Another theme is only seen with the next frame, and the colors change from there.
    for (let frames = 0; frames < 2; frames++)
      await new Promise((done) => requestAnimationFrame(done));
    await Promise.race([
      Promise.all(document.getAnimations().map(({ finished }) => finished.catch(() => undefined))),
      new Promise((done) => setTimeout(done, 1000)),
    ]);
  });
  return page.evaluate(() => {
    const parse = (value: string) => {
      const match = /rgba?\(([^)]+)\)/.exec(value);
      if (!match) return null;
      const [r, g, b, a = 1] = match[1]
        .split(/[\s,/]+/)
        .filter(Boolean)
        .map(Number);
      return { r, g, b, a };
    };
    const luminance = ({ r, g, b }: { r: number; g: number; b: number }) => {
      const f = (v: number) => {
        const c = v / 255;
        return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
      };
      return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b);
    };
    const background = (element: Element) => {
      for (let node: Element | null = element; node; node = node.parentElement) {
        const colour = parse(getComputedStyle(node).backgroundColor);
        if (colour && colour.a > 0.9) return colour;
      }
      return { r: 255, g: 255, b: 255, a: 1 };
    };
    const skipped =
      'details:not([open]) > :not(summary), [aria-hidden="true"], .sr-only, .visually-hidden, .slide-canvas, .ppt-slide-map, svg, :disabled, [aria-disabled="true"], fieldset:disabled';
    const failures: string[] = [];
    for (const element of document.querySelectorAll('body *')) {
      const text = [...element.childNodes]
        .filter((node) => node.nodeType === Node.TEXT_NODE)
        .map((node) => node.textContent!.trim())
        .join('');
      if (!text || element.closest(skipped)) continue;
      const style = getComputedStyle(element);
      const box = element.getBoundingClientRect();
      if (!box.width || !box.height || style.visibility === 'hidden' || Number(style.opacity) < 1)
        continue;
      const fg = parse(style.color);
      if (!fg) continue;
      const [hi, lo] = [luminance(fg), luminance(background(element))].sort((x, y) => y - x);
      const ratio = (hi + 0.05) / (lo + 0.05);
      const size = parseFloat(style.fontSize);
      const large = size >= 24 || (size >= 18.66 && Number(style.fontWeight) >= 600);
      if (ratio < (large ? 3 : 4.5))
        failures.push(
          `${ratio.toFixed(2)} "${text.slice(0, 24)}" ${style.color} <${element.tagName}>`,
        );
    }
    return failures;
  });
}
