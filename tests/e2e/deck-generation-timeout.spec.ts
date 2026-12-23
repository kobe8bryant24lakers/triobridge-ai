import { expect, test, type Route } from '@playwright/test';
import { BUILD, chooseAction, send } from './shell-helpers';

test('a deck from an attached file finishes after the model timeout, and a reply can still be stopped', async ({
  page,
}) => {
  await page.addInitScript(() => {
    const profile = {
      id: 'delayed',
      name: 'Delayed test model',
      model: 'fixture',
      apiFormat: 'anthropic',
      baseUrl: location.origin + '/delayed-model/v1',
      timeoutSeconds: 60,
    };
    localStorage.setItem(
      'triobridge.profiles.v1',
      JSON.stringify({
        version: 1,
        profiles: [profile],
        activeId: profile.id,
      }),
    );
  });
  await page.goto('/?demo-host=powerpoint');
  await page.getByRole('button', { name: '添加内容' }).click();
  await page.getByRole('menuitem', { name: '参考文件…' }).click();
  await page.getByLabel('选择素材文件', { exact: true }).setInputFiles({
    name: 'workshop.md',
    mimeType: 'text/markdown',
    buffer: Buffer.from('Workshop attendance was 24.'),
  });
  await expect(page.getByRole('button', { name: '参考文件 · 1', exact: true })).toBeVisible();
  await chooseAction(page, '做一份 PPT');
  await page.clock.install();
  const endpoint = '**/delayed-model/v1/messages';
  /** Holds the next model request until the test answers it. */
  async function held(action: () => Promise<void>) {
    let hold!: (route: Route) => void;
    const pending = new Promise<Route>((resolve) => {
      hold = resolve;
    });
    await page.route(endpoint, hold, { times: 1 });
    await action();
    return pending;
  }
  const answer = (route: Route, value: unknown) =>
    route.fulfill({
      json: { stop_reason: 'end_turn', content: [{ type: 'text', text: JSON.stringify(value) }] },
    });
  // The plan comes first. It may arrive after the model's usual timeout.
  const planning = await held(() => send(page, 'Summarize the workshop in 2 slides.'));
  expect(planning.request().postData()).toContain('Workshop attendance was 24.');
  await page.clock.fastForward(65_000);
  await answer(planning, {
    title: 'Workshop review',
    slides: [
      { title: 'Workshop attendance', layout: 'cover', points: ['24 participants'], sources: [] },
      { title: 'Next steps', layout: 'closing', points: ['Collect feedback'], sources: [] },
    ],
  });
  const plan = page.getByRole('region', { name: '页面规划', exact: true });
  await expect(plan.getByRole('button', { name: /^第 1 页 / })).toContainText(
    'Workshop attendance',
  );
  const deck = {
    title: 'Workshop review',
    slides: [
      { title: 'Workshop attendance', layout: 'cover', subtitle: '24 participants' },
      { title: 'Next steps', layout: 'closing', subtitle: 'Collect feedback' },
    ],
  };
  const building = await held(() => plan.getByRole('button', { name: BUILD }).click());
  await page.clock.fastForward(65_000);
  await answer(building, deck);
  const card = page.getByRole('region', { name: '演示稿', exact: true });
  await expect(card.getByRole('heading', { name: deck.title })).toBeVisible();
  await expect(card.getByRole('figure', { name: '第 1 页预览' })).toContainText('24 participants');

  // A reply refines the deck; Stop ends it and keeps the deck as it was.
  const refining = await held(() => send(page, '更简洁'));
  await page.getByRole('button', { name: '停止', exact: true }).click();
  await expect(card.getByText('已停止，之前的资料与预览仍保留。')).toBeVisible();
  await expect(card.getByRole('heading', { name: deck.title })).toBeVisible();
  await refining.abort();
});
