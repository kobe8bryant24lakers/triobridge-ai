import { render } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { useKeeping, type ToKeep } from '../src/components/assistant/useKeeping';

function Thread({
  requests,
  busy = false,
  write,
}: {
  requests: ToKeep[];
  busy?: boolean;
  write?: Parameters<typeof useKeeping>[0];
}) {
  useKeeping(write, requests, busy);
  return null;
}

describe('keeping requests', () => {
  it('waits until one stands still, and writes it again only when something is new', () => {
    const write = vi.fn(async () => {});
    const turn = vi.fn(() => ({ words: 'One' }));
    const one: ToKeep = { id: 1, state: 'a', turn };
    const view = render(<Thread requests={[one]} write={write} busy />);
    expect(turn).not.toHaveBeenCalled();
    view.rerender(<Thread requests={[one]} write={write} />);
    view.rerender(<Thread requests={[{ ...one, state: 'b' }]} write={write} />);
    // What is to be kept is the same.
    expect(turn).toHaveBeenCalledTimes(2);
    expect(write).toHaveBeenCalledTimes(1);
    const next = { id: 1, state: 'c', turn: () => ({ words: 'One', files: 2 }) };
    view.rerender(<Thread requests={[next]} write={write} />);
    const [[first], [second]] = write.mock.calls as unknown as [{ id: string; at: number }][];
    expect(second).toEqual({ ...first, files: 2 });
  });

  it('keeps what was said before it could be kept', () => {
    const write = vi.fn(async () => {});
    const requests = [{ id: 1, state: 'a', turn: () => ({ words: 'One' }) }];
    const view = render(<Thread requests={requests} />);
    view.rerender(<Thread requests={requests} write={write} />);
    expect(write).toHaveBeenCalledWith(expect.objectContaining({ words: 'One' }));
  });

  it('never stands in the way of the conversation', () => {
    const write = vi.fn(async () => {});
    const broken = () => {
      throw new Error('Nobody thought of this.');
    };
    const requests = [
      { id: 1, state: 'a', turn: broken },
      { id: 2, state: 'a', turn: () => undefined },
      { id: 3, state: 'a', turn: () => ({ words: 'Three' }) },
    ];
    render(<Thread requests={requests} write={write} />);
    expect(write).toHaveBeenCalledTimes(1);
  });
});
