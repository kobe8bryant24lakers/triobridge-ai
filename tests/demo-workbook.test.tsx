import { act, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it } from 'vitest';
import { DemoWorkbook } from '../src/components/DemoWorkbook';
import type { Step } from '../src/workbook/types';
import { bookWith } from './helpers/book';

const sample = () =>
  bookWith({
    Sales: {
      cells: [
        ['Month', 'Units'],
        ['Jan', 1200],
        ['Feb', 0.5],
      ],
      formats: { B2: '#,##0', B3: '0%' },
    },
    Notes: [['Nothing yet']],
  });

describe('the browser demo’s workbook', () => {
  it('shows cells as Excel does, one sheet at a time', async () => {
    render(<DemoWorkbook book={sample()} />);
    const sales = screen.getByRole('table', { name: 'Sales', hidden: true });
    const shown = within(sales)
      .getAllByRole('cell', { hidden: true })
      .map((cell) => cell.textContent);
    expect(shown.slice(1)).toEqual(['Month', 'Units', 'Jan', '1,200', 'Feb', '50%']);
    await userEvent.click(screen.getByRole('button', { name: 'Notes', hidden: true }));
    expect(screen.getByRole('table', { name: 'Notes', hidden: true })).toBeInTheDocument();
  });

  it('opens for what is changed, and for cells that are gone to', async () => {
    const book = sample();
    const { container } = render(<DemoWorkbook book={book} />);
    const run = (step: Step) =>
      act(async () => {
        await book.run([step], 'book');
      });
    const selected = () =>
      [...container.querySelectorAll('[data-selected]')].map((cell) => cell.textContent);
    expect(container.querySelector('details')!.open).toBe(false);
    expect(selected()).toEqual(['Month']);
    await run({ do: 'select', sheet: 'Sales', range: 'B2:B3' });
    expect(container.querySelector('details')!.open).toBe(true);
    expect(selected()).toEqual(['1,200', '50%']);
    await run({ do: 'write', sheet: 'Sales', range: 'B2', cells: [[7]] });
    expect(selected()).toEqual(['7', '50%']);
    await run({ do: 'select', sheet: 'Notes', range: 'A1' });
    expect(selected()).toEqual(['Nothing yet']);
  });
});
