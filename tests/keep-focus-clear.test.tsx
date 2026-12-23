import { act, fireEvent, render, screen } from '@testing-library/react';
import { useRef } from 'react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { useKeepFocusClear } from '../src/ui/useKeepFocusClear';

// The page is 600px tall and the bar covers it from 560. jsdom has no layout, so the boxes are
// given: 写报告 ends at 588, 28px under the bar.
function Page() {
  const bar = useRef<HTMLDivElement>(null);
  useKeepFocusClear(bar);
  return (
    <main>
      <button type="button">改写润色</button>
      <button type="button">写报告</button>
      <div ref={bar} data-testid="bar">
        <textarea aria-label="输入要求" />
      </div>
    </main>
  );
}
const at = (top: number, height: number) => ({ top, bottom: top + height, height }) as DOMRect;
const scrollBy = vi.fn();
const frame = () => act(() => new Promise((done) => requestAnimationFrame(() => done(undefined))));

beforeEach(() => {
  scrollBy.mockReset();
  document.documentElement.scrollBy = scrollBy as unknown as typeof scrollBy & Element['scrollBy'];
  render(<Page />);
  vi.spyOn(screen.getByTestId('bar'), 'getBoundingClientRect').mockReturnValue(at(560, 40));
  vi.spyOn(screen.getByText('改写润色'), 'getBoundingClientRect').mockReturnValue(at(100, 44));
  vi.spyOn(screen.getByText('写报告'), 'getBoundingClientRect').mockReturnValue(at(544, 44));
});
afterEach(() => vi.restoreAllMocks());

describe('keeping what has the focus clear of a pinned bar', () => {
  it('moves up what the keyboard reaches under the bar, and nothing else', async () => {
    act(() => screen.getByText('改写润色').focus());
    await frame();
    expect(scrollBy).not.toHaveBeenCalled();
    act(() => screen.getByText('写报告').focus());
    await frame();
    // By what is covered and a little room.
    expect(scrollBy).toHaveBeenCalledWith({ top: 36 });
  });

  it('leaves it under the pointer until the click is over', async () => {
    const button = screen.getByText('写报告');
    const click = vi.fn();
    button.addEventListener('click', click);
    // Pressing a button gives it the focus in most browsers, and a press can last many frames.
    fireEvent.pointerDown(button);
    act(() => button.focus());
    await frame();
    await frame();
    expect(scrollBy).not.toHaveBeenCalled();
    fireEvent.pointerUp(button);
    fireEvent.click(button);
    expect(scrollBy).not.toHaveBeenCalled();
    expect(click).toHaveBeenCalledTimes(1);
    await frame();
    expect(scrollBy).toHaveBeenCalledTimes(1);
  });

  it('does the same when the press turns into a drag or a scroll', async () => {
    const button = screen.getByText('写报告');
    fireEvent.pointerDown(button);
    act(() => button.focus());
    fireEvent.pointerCancel(button);
    await frame();
    await frame();
    expect(scrollBy).toHaveBeenCalledTimes(1);
    // And the keyboard is as it was afterwards.
    act(() => screen.getByText('改写润色').focus());
    act(() => button.focus());
    await frame();
    expect(scrollBy).toHaveBeenCalledTimes(2);
  });
});
