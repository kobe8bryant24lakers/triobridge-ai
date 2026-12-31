import { useState } from 'react';
import { t } from '../../../i18n';

/** Whether changes to the deck wait for a click, or are made at once. */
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

/** The chosen mode, which stays chosen: in every window and at the next start. */
export function useEditMode(): [EditMode, (mode: EditMode) => void] {
  const [mode, setMode] = useState<EditMode>(() => {
    try {
      return localStorage.getItem(KEY) === 'auto' ? 'auto' : 'ask';
    } catch {
      return 'ask';
    }
  });
  return [
    mode,
    (next) => {
      setMode(next);
      try {
        localStorage.setItem(KEY, next);
      } catch {
        // Office can restrict a pane's storage. Then it holds for this window.
      }
    },
  ];
}
