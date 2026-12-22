import { useId } from 'react';
import { t, type UiLanguage } from '../../i18n';
import { assistantTasks } from '../../core/tasks';
import type { HostKind, TaskSpec } from '../../core/types';
import { pptActions } from './powerpoint/actions';

export interface Start {
  taskId: string;
  /** Sends at once with the selection; otherwise pins the task and waits for words. */
  send: boolean;
  /** For a translation: the target language id. */
  language?: string;
}

interface Starter extends Start {
  /** For a starter that says more than its action's name: which way a translation goes. */
  label?: string;
}

function startersFor(host: HostKind, language: UiLanguage): Starter[] {
  // 对话… comes last in every app: a question without the document.
  return [...hostStarters(host, language), { taskId: 'chat', send: false }];
}

function hostStarters(host: HostKind, language: UiLanguage): Starter[] {
  // PowerPoint's starters pin an action and wait for words.
  if (host === 'powerpoint')
    return [
      { taskId: 'deck', send: false },
      { taskId: 'slides', send: false },
    ];
  if (host === 'excel')
    return [
      { taskId: 'formula', send: false },
      { taskId: 'explain', send: true },
      { taskId: 'analyze', send: true },
      { taskId: 'table', send: false },
    ];
  // Translation goes the other way from the interface language.
  const english = language === 'en';
  return [
    { taskId: 'rewrite', send: true },
    { taskId: 'summarize', send: true },
    {
      taskId: 'translate',
      send: true,
      language: english ? '简体中文' : '英语',
      label: english ? 'Translate to Chinese' : '翻译成英文',
    },
    { taskId: 'generate', send: false },
    { taskId: 'report', send: false },
  ];
}

/**
 * A starter's words: its action's name, with … when it waits for the request to be typed.
 * 修改选中的页 works on what is selected, so it reads as a whole sentence without one.
 */
export function starterLabel(task: TaskSpec, waits: boolean): string {
  return waits && task.id !== 'slides' ? `${task.label}…` : task.label;
}

/** The ways to begin, shown while the conversation is empty. */
export function Starters({
  host,
  language,
  onStart,
  disabled,
}: {
  host: HostKind;
  language: UiLanguage;
  onStart: (start: Start) => void;
  disabled: boolean;
}) {
  const id = useId();
  const tasks = host === 'powerpoint' ? pptActions() : assistantTasks(host);
  return (
    <section className="assistant-starters" aria-labelledby={`${id}-title`}>
      <p id={`${id}-title`} className="assistant-starters-title">
        {host === 'excel'
          ? t('选中数据后从这里开始，或直接提问', 'Select data and start here, or ask a question')
          : host === 'powerpoint'
            ? t(
                '选中幻灯片后从这里开始，或直接输入要求',
                'Select slides and start here, or just type a request',
              )
            : t(
                '选中文字后从这里开始，或直接输入要求',
                'Select text and start here, or type a request',
              )}
      </p>
      <ul>
        {startersFor(host, language).map(({ label, ...start }) => {
          const task = tasks.find((item) => item.id === start.taskId)!;
          return (
            <li key={start.taskId}>
              <button
                type="button"
                className="assistant-starter"
                aria-labelledby={`${id}-${start.taskId}-label`}
                aria-describedby={`${id}-${start.taskId}-description`}
                disabled={disabled}
                onClick={() => onStart(start)}
              >
                <span id={`${id}-${start.taskId}-label`} className="assistant-starter-label">
                  {label ?? starterLabel(task, !start.send)}
                </span>
                <span
                  id={`${id}-${start.taskId}-description`}
                  className="assistant-starter-description"
                >
                  {task.description}
                </span>
              </button>
            </li>
          );
        })}
      </ul>
    </section>
  );
}
