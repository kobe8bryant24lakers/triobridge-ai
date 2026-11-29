import { fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { ExistingSlideTextEditor } from '../src/components/ExistingSlideTextEditor';
import type { EditProposal, PresentationSnapshot } from '../src/presentation/types';

function snapshot(): PresentationSnapshot {
  return {
    scope: 'all',
    size: { width: 960, height: 540 },
    skipped: 0,
    selectedShapeIds: [],
    slideIds: ['a', 'b'],
    slides: ['a', 'b'].map((id, index) => ({
      id,
      index,
      title: '同名页',
      shapes: [
        {
          id: '1',
          name: '标题',
          type: 'TextBox',
          role: 'title',
          text: '原文',
          left: 30,
          top: 30,
          width: 500,
          height: 80,
        },
      ],
    })),
  };
}

describe('direct slide text edits', () => {
  it('collects edits across slides that reuse object IDs and preserves edits until staging succeeds', () => {
    const source = snapshot();
    let proposal: EditProposal | undefined;
    let ready = false;
    const stage = vi.fn(async (make: () => EditProposal, onStaged: () => void) => {
      proposal = make();
      if (ready) onStaged();
    });
    render(
      <ExistingSlideTextEditor
        source={source}
        preview={source}
        disabled={false}
        stage={stage}
        initialSlide="a"
      />,
    );
    fireEvent.change(screen.getByRole('textbox', { name: '修改后的文字' }), {
      target: { value: '第一处' },
    });
    fireEvent.change(screen.getByRole('combobox', { name: /要修改的页面/ }), {
      target: { value: 'b' },
    });
    fireEvent.change(screen.getByRole('textbox', { name: '修改后的文字' }), {
      target: { value: '' },
    });
    fireEvent.click(screen.getByRole('button', { name: '预览 2 处文字改动' }));
    expect(proposal?.changes).toEqual([
      { slideId: 'a', shapeId: '1', text: '第一处' },
      { slideId: 'b', shapeId: '1', text: '' },
    ]);
    expect(screen.getByRole('button', { name: '预览 2 处文字改动' })).toBeEnabled();
    ready = true;
    fireEvent.click(screen.getByRole('button', { name: '预览 2 处文字改动' }));
    expect(screen.getByRole('button', { name: '预览文字改动' })).toBeDisabled();
  });

  it('discards pending text when the source is replaced even when object IDs and original text match', () => {
    const source = snapshot(),
      stage = vi.fn();
    const { rerender } = render(
      <ExistingSlideTextEditor
        source={source}
        preview={source}
        disabled={false}
        stage={stage}
        initialSlide="a"
      />,
    );
    fireEvent.change(screen.getByRole('textbox', { name: '修改后的文字' }), {
      target: { value: '上一份稿的修改' },
    });
    const next = snapshot();
    rerender(
      <ExistingSlideTextEditor
        source={next}
        preview={next}
        disabled={false}
        stage={stage}
        initialSlide="a"
      />,
    );
    expect(screen.getByRole('textbox', { name: '修改后的文字' })).toHaveValue('原文');
    expect(screen.getByRole('button', { name: '预览文字改动' })).toBeDisabled();
  });
});
