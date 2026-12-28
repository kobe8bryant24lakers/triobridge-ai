import { expect, it } from 'vitest';
import { shiftOf } from '../src/workbook/steps';

it('a step that moves cells is known by those that come and go with it', () => {
  expect(shiftOf({ do: 'insert', sheet: 'S', range: '3:4', move: 'down' })).toMatchObject({
    added: true,
    along: 'rows',
    area: { top: 3, bottom: 4 },
  });
  expect(shiftOf({ do: 'delete', sheet: 'S', range: 'B2:B9', move: 'left' })).toMatchObject({
    added: false,
    along: 'columns',
  });
  expect(shiftOf({ do: 'select', sheet: 'S', range: 'B2' })).toBeUndefined();
});
