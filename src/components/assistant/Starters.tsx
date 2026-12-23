import { useId } from 'react';
import { t, type UiLanguage } from '../../i18n';
import { assistantTasks } from '../../core/tasks';
import type { HostKind, TaskSpec } from '../../core/types';
import {
  BulletList,
  DesignIdeas,
  FilePenLine,
  FileTable,
  Formula,
  MessageCircle,
  Pencil,
  Search,
  SlideEdit,
  Slides,
  TableAdd,
  Translate,
  Trending,
  type Icon,
} from '../../ui/icons';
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
      { taskId: 'redesign', send: false },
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
 * 修改选中的页 and 重做选中的页 work on what is selected, so they read as whole sentences
 * without one.
 */
export function starterLabel(task: TaskSpec, waits: boolean): string {
  return waits && !['slides', 'redesign'].includes(task.id) ? `${task.label}…` : task.label;
}

const ICONS: Record<string, Icon> = {
  rewrite: Pencil,
  summarize: BulletList,
  translate: Translate,
  generate: FilePenLine,
  report: FileTable,
  formula: Formula,
  explain: Search,
  analyze: Trending,
  table: TableAdd,
  deck: Slides,
  slides: SlideEdit,
  redesign: DesignIdeas,
  chat: MessageCircle,
};

/** How to begin, over the starters. */
function heading(host: HostKind): string {
  if (host === 'excel')
    return t('选中数据，然后提问或输入要求', 'Select data, then say what you want');
  if (host === 'powerpoint')
    return t('选中幻灯片，或直接说要做什么', 'Select slides, or say what to make');
  return t('选中文字，然后输入要求', 'Select text, then say what you want');
}

/**
 * The ways to begin, shown while the conversation is empty: one row each, with a few words on
 * what it does where they fit. A note that doesn't fit leaves its row whole (assistant.css);
 * it still describes the button.
 */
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
      <h2 id={`${id}-title`} className="assistant-starters-title">
        {heading(host)}
      </h2>
      <ul>
        {startersFor(host, language).map(({ label, ...start }) => {
          const task = tasks.find((item) => item.id === start.taskId)!;
          const TaskIcon = ICONS[task.id];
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
                <span className="assistant-starter-icon">
                  <TaskIcon size={16} />
                </span>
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
