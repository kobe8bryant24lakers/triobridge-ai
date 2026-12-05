import { createRef, useRef, useState } from 'react';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { AutoGrowTextarea } from '../src/ui/AutoGrowTextarea';
import { Chip } from '../src/ui/Chip';
import { Dialog } from '../src/ui/Dialog';
import type { MenuEntry } from '../src/ui/MenuButton';
import { SplitButton } from '../src/ui/SplitButton';
import { stubDialogMethods } from './helpers/dialog';

stubDialogMethods();

const alternatives = (onPick = vi.fn()): MenuEntry[] => [
  { kind: 'item', id: 'insert', label: 'Insert', onSelect: () => onPick('insert') },
  { kind: 'item', id: 'copy', label: 'Copy', onSelect: () => onPick('copy') },
];

describe('SplitButton', () => {
  it('runs the main action and offers the others', async () => {
    const user = userEvent.setup();
    const onClick = vi.fn();
    const onPick = vi.fn();
    render(
      <SplitButton
        label="Replace"
        onClick={onClick}
        menuLabel="More ways to write"
        entries={alternatives(onPick)}
      />,
    );
    await user.click(screen.getByRole('button', { name: 'Replace' }));
    expect(onClick).toHaveBeenCalledOnce();
    const toggle = screen.getByRole('button', { name: 'More ways to write' });
    expect(toggle).toHaveAttribute('aria-haspopup', 'menu');
    toggle.focus();
    await user.keyboard('{Enter}{ArrowDown}{Enter}');
    expect(onPick).toHaveBeenCalledWith('copy');
    expect(toggle).toHaveFocus();
  });

  it('exposes its toggle through toggleRef', () => {
    const ref = createRef<HTMLButtonElement>();
    render(
      <SplitButton
        label="Replace"
        onClick={vi.fn()}
        menuLabel="More ways to write"
        entries={alternatives()}
        toggleRef={ref}
      />,
    );
    expect(ref.current).toBe(screen.getByRole('button', { name: 'More ways to write' }));
  });

  it('opens the menu above the button when there is no room below', async () => {
    // A split button pinned near the bottom of a 768px viewport, with a 120px menu.
    const rect = (top: number, height: number, left = 0, width = 200) =>
      ({
        top,
        bottom: top + height,
        height,
        left,
        right: left + width,
        width,
        x: left,
        y: top,
      }) as DOMRect;
    const spy = vi
      .spyOn(HTMLElement.prototype, 'getBoundingClientRect')
      .mockImplementation(function (this: HTMLElement) {
        if (this.classList.contains('ui-menu')) return rect(740, 120, 8);
        if (this.classList.contains('ui-menu-button')) return rect(700, 32, 140, 32);
        return rect(0, 0);
      });
    render(
      <SplitButton label="Write" onClick={vi.fn()} menuLabel="More" entries={alternatives()} />,
    );
    await userEvent.click(screen.getByRole('button', { name: 'More' }));
    // Its bottom moves from 860 to 4px above the button's top, at 696.
    expect(screen.getByRole('menu').style.transform).toBe('translate(0px, -164px)');
    spy.mockRestore();
  });

  it('is a plain button without alternatives', () => {
    render(<SplitButton label="Copy" onClick={vi.fn()} menuLabel="More" entries={[]} />);
    expect(screen.getByRole('button', { name: 'Copy' })).toBeInTheDocument();
    expect(screen.queryByRole('button', { name: 'More' })).not.toBeInTheDocument();
  });
});

describe('Chip', () => {
  it('is a button named by its label', async () => {
    const onClick = vi.fn();
    render(<Chip label="Shorter" onClick={onClick} />);
    await userEvent.click(screen.getByRole('button', { name: 'Shorter' }));
    expect(onClick).toHaveBeenCalledOnce();
  });
});

function DialogHarness({
  busy = false,
  onCancel,
  initiallyOpen = true,
}: {
  busy?: boolean;
  onCancel: () => void;
  initiallyOpen?: boolean;
}) {
  const [open, setOpen] = useState(initiallyOpen);
  const opener = useRef<HTMLButtonElement>(null);
  const back = useRef<HTMLButtonElement>(null);
  return (
    <>
      <button ref={opener} type="button" onClick={() => setOpen(true)}>
        Opener
      </button>
      {open && (
        <Dialog
          title="Replace the selection?"
          busy={busy}
          initialFocus={back}
          returnFocus={opener.current}
          onCancel={() => {
            onCancel();
            setOpen(false);
          }}
          footer={
            <>
              <button ref={back} type="button" onClick={() => setOpen(false)}>
                Back
              </button>
              <button type="button">Write</button>
            </>
          }
        >
          <p>Body</p>
        </Dialog>
      )}
    </>
  );
}

describe('Dialog', () => {
  it('is named by its title, traps Tab and closes on Escape', async () => {
    const user = userEvent.setup();
    const onCancel = vi.fn();
    render(<DialogHarness onCancel={onCancel} />);
    expect(screen.getByRole('dialog', { name: 'Replace the selection?' })).toBeInTheDocument();
    expect(screen.getByRole('button', { name: 'Back' })).toHaveFocus();
    await user.keyboard('{Tab}');
    expect(screen.getByRole('button', { name: 'Write' })).toHaveFocus();
    await user.keyboard('{Tab}');
    expect(screen.getByRole('button', { name: 'Back' })).toHaveFocus();
    await user.keyboard('{Escape}');
    expect(onCancel).toHaveBeenCalledOnce();
  });

  it('ignores Escape while busy', async () => {
    const user = userEvent.setup();
    const onCancel = vi.fn();
    render(<DialogHarness busy onCancel={onCancel} />);
    await user.keyboard('{Escape}');
    expect(onCancel).not.toHaveBeenCalled();
  });

  it('returns focus to returnFocus when closed', async () => {
    const user = userEvent.setup();
    render(<DialogHarness onCancel={vi.fn()} initiallyOpen={false} />);
    await user.click(screen.getByRole('button', { name: 'Opener' }));
    await user.click(screen.getByRole('button', { name: 'Back' }));
    await waitFor(() => expect(screen.getByRole('button', { name: 'Opener' })).toHaveFocus());
  });
});

describe('AutoGrowTextarea', () => {
  it('grows with lines up to maxRows', () => {
    const { rerender } = render(
      <AutoGrowTextarea aria-label="Box" value="one" onChange={vi.fn()} />,
    );
    const box = screen.getByRole('textbox', { name: 'Box' });
    expect(box).toHaveAttribute('rows', '1');
    rerender(<AutoGrowTextarea aria-label="Box" value={'1\n2\n3'} onChange={vi.fn()} />);
    expect(box).toHaveAttribute('rows', '3');
    rerender(
      <AutoGrowTextarea aria-label="Box" value={'1\n2\n3\n4\n5\n6\n7\n8\n9'} onChange={vi.fn()} />,
    );
    expect(box).toHaveAttribute('rows', '4');
  });
});
