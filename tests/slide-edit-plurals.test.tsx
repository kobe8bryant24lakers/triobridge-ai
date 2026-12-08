import { act, fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { PresentationEdit } from '../src/components/PresentationEdit';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { setUiLanguage } from '../src/i18n';
import { createDemoPresentation } from '../src/office/presentation-demo';

// English counts in Edit slides: one edit on one slide reads in the singular.
beforeEach(() => {
  act(() => setUiLanguage('en'));
});
afterEach(() => {
  act(() => setUiLanguage('zh-CN'));
});

function setup(reply: object) {
  const props: PresentationRuntime = {
    access: createDemoPresentation(vi.fn()),
    context: { materials: [], includeImages: false },
    busy: false,
    demo: false,
    modelStamp: 'model',
    run: async (_label, work) => work(new AbortController().signal),
    request: vi.fn<PresentationRuntime['request']>().mockResolvedValue(JSON.stringify(reply)),
    notify: vi.fn(),
  };
  render(<PresentationEdit {...props} />);
}
const retitle = (ids: string[]) =>
  ids.map((slideId) => ({ slideId, shapeId: 'title', text: 'New title ' + slideId }));

async function propose(scope?: 'all') {
  if (scope)
    await userEvent.selectOptions(screen.getByRole('combobox', { name: 'Slide range' }), scope);
  await userEvent.click(screen.getByRole('button', { name: 'Read slides and objects' }));
  fireEvent.change(screen.getByLabelText('Editing instructions'), {
    target: { value: 'Retitle' },
  });
  await userEvent.click(screen.getByRole('button', { name: 'Generate edit proposal' }));
  return within(await screen.findByRole('group', { name: 'Apply changes' }));
}

describe('counts in Edit slides', () => {
  it('uses the singular for one edit on one slide', async () => {
    setup({ summary: 'Retitle', changes: retitle(['demo-1']) });
    const bar = await propose();
    expect(screen.getByText('1 selected edit on slide 1.')).toBeInTheDocument();
    expect(
      bar.getByText('Apply to slide 1 in the open PowerPoint presentation.'),
    ).toBeInTheDocument();
  });

  it('keeps the plural for edits on several slides', async () => {
    setup({ summary: 'Retitle', changes: retitle(['demo-1', 'demo-2']) });
    const bar = await propose('all');
    expect(screen.getByText('2 selected edits on slides 1–2.')).toBeInTheDocument();
    expect(
      bar.getByText('Apply to slides 1–2 in the open PowerPoint presentation.'),
    ).toBeInTheDocument();
  });

  it('counts one slide edit in the singular', async () => {
    setup({
      summary: 'Retitle and set a background',
      changes: retitle(['demo-1']),
      actions: [
        { kind: 'background', slideId: 'demo-1', fill: { kind: 'solid', color: '#FFFFFF' } },
      ],
    });
    await propose();
    const preview = screen.getByRole('region', { name: 'Change preview' });
    expect(within(preview).getByText(/1 object · 1 slide edit$/)).toBeInTheDocument();
  });
});
