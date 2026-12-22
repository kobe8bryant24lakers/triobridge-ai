import { useState } from 'react';
import { fireEvent, render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { DeckTitle } from '../src/components/DeckTitle';

function renderTitle(initial = '季度复盘') {
  const onChange = vi.fn();
  function Harness() {
    const [value, setValue] = useState(initial);
    return (
      <>
        <DeckTitle
          heading
          label="文件标题"
          value={value}
          onChange={(next) => {
            onChange(next);
            setValue(next);
          }}
        />
        <button type="button">别处</button>
      </>
    );
  }
  render(<Harness />);
  return { onChange };
}
const pencil = () => screen.getByRole('button', { name: '修改文件标题' });
const field = () => screen.getByRole('textbox', { name: '文件标题' });

describe("a deck's title", () => {
  it('reads as a heading until its pencil turns it into a field', async () => {
    renderTitle();
    expect(screen.getByRole('heading', { name: '季度复盘' })).toBeInTheDocument();
    expect(screen.queryByRole('textbox')).not.toBeInTheDocument();
    await userEvent.click(pencil());
    expect(field()).toHaveFocus();
    expect(field()).toHaveValue('季度复盘');
    // The whole title is selected, so typing replaces it.
    await userEvent.keyboard('年度总结{Enter}');
    expect(screen.getByRole('heading', { name: '年度总结' })).toBeInTheDocument();
    expect(pencil()).toHaveFocus();
  });

  it('puts the title back on Escape', async () => {
    renderTitle();
    await userEvent.click(pencil());
    await userEvent.keyboard('写错了{Escape}');
    expect(screen.getByRole('heading', { name: '季度复盘' })).toBeInTheDocument();
    expect(pencil()).toHaveFocus();
  });

  it('keeps the text when the focus goes elsewhere, and leaves the focus there', async () => {
    renderTitle();
    await userEvent.click(pencil());
    await userEvent.keyboard('年度总结');
    await userEvent.click(screen.getByRole('button', { name: '别处' }));
    expect(screen.getByRole('heading', { name: '年度总结' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '别处' })).toHaveFocus();
  });

  it('stays open while an input method is choosing characters', async () => {
    renderTitle();
    await userEvent.click(pencil());
    fireEvent.keyDown(field(), { key: 'Enter', isComposing: true });
    expect(field()).toBeInTheDocument();
    fireEvent.keyDown(field(), { key: 'Enter', keyCode: 229 });
    expect(field()).toBeInTheDocument();
  });

  it('says when there is no title', () => {
    renderTitle('');
    expect(screen.getByRole('heading', { name: '未填写标题' })).toBeInTheDocument();
  });
});
