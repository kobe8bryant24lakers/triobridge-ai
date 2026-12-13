import type { WriteKind, WritePlan } from './types';

/**
 * Whether Apply asks before writing. The result card is the preview, so most writes happen at
 * once; a formula asks only when it would replace what a cell holds or fill a column.
 */
export function needsConfirmation(kind: WriteKind, plan: WritePlan, choice?: string): boolean {
  return kind === 'formula' && (Boolean(plan.overwrites) || choice === 'column');
}
