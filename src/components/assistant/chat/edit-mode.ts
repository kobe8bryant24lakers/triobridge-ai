import { useState } from 'react';
import { t } from '../../../i18n';

/** Whether changes to the file wait for a click, or are made at once. */
export type EditMode = 'ask' | 'auto';

const KEY = 'triobridge.edit-mode.v1';

export const editModes = (): { id: EditMode; label: string; description: string }[] => [
  {
    id: 'ask',
    label: t('先问我', 'Ask first'),
    description: t('列出改动，由你点“应用”', 'Lists the changes; you apply them'),
  },
  {
    id: 'auto',
    label: t('自动编辑', 'Auto-edit'),
    description: t('直接修改，每次都能撤销', 'Makes them at once; Undo is on each'),
  },
];

/** Something chosen that stays chosen: in every window and at the next start. */
function useKept<T extends string>(key: string, values: readonly [T, ...T[]]): [T, (v: T) => void] {
  const [value, setValue] = useState<T>(() => {
    try {
      const kept = localStorage.getItem(key) as T;
      return values.includes(kept) ? kept : values[0];
    } catch {
      return values[0];
    }
  });
  return [
    value,
    (next) => {
      setValue(next);
      try {
        localStorage.setItem(key, next);
      } catch {
        // Office can restrict a pane's storage. Then it holds for this window.
      }
    },
  ];
}
export const useEditMode = (): [EditMode, (mode: EditMode) => void] =>
  useKept<EditMode>(KEY, ['ask', 'auto']);

/** Whether changes to a document are written as tracked changes: they are, until it is turned off. */
export function useTrackChanges(): [boolean, (on: boolean) => void] {
  const [value, setValue] = useKept('triobridge.track-changes.v1', ['on', 'off']);
  return [value === 'on', (on) => setValue(on ? 'on' : 'off')];
}
