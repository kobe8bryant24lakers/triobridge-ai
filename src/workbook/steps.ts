import { parseArea, type Shift } from './refs';
import type { Step } from './types';

/** What a step does to the places of other cells. */
export function shiftOf(step: Step): Shift | undefined {
  if (step.do !== 'insert' && step.do !== 'delete') return undefined;
  return {
    area: parseArea(step.range, step.sheet)!,
    added: step.do === 'insert',
    along: step.move === 'down' || step.move === 'up' ? 'rows' : 'columns',
  };
}
