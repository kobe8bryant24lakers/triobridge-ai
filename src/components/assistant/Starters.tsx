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

export interface Start {
  taskId: string;
  /** Sends at once with the selection; otherwise pins the task and waits for words. */
  send: boolean;
  /** For a translation: the target language id. */
  language?: string;
  /** In PowerPoint, the request itself, sent at once or put into the box to be finished. */
  words?: string;
}

interface Starter extends Start {
  /** For a starter that says more than its action's name: which way a translation goes. */
  label?: string;
  description?: string;
}

/** PowerPoint's are requests like any other: the assistant decides what to do. */
function deckStarters(): Starter[] {
  return [
    {
      taskId: 'improve',
      send: true,
      label: t('改进整份演示稿', 'Improve the whole deck'),
      description: t('重点更清楚，版式更好看', 'Clearer points, better layouts'),
      words: t(
        '改进整份演示稿：让每一页讲清一个重点，重做太挤或太平淡的页，统一字号和颜色。',
        'Improve the whole deck: one clear message a slide, better layouts where slides are crowded or plain, and the same sizes and colors throughout.',
      ),
    },
    {
      taskId: 'slide',
      send: true,
      label: t('改进选中的页', 'Improve the selected slide'),
      description: t('讲清重点，换更合适的版式', 'Its message and its layout'),
      words: t(
        '改进选中的页：讲清重点，用更合适的版式。',
        'Improve the selected slide: make its message clear and give it a better layout.',
      ),
    },
    {
      taskId: 'new',
      send: false,
      label: t('做一份新的…', 'Make a new deck…'),
      description: t('说明主题、听众和页数', 'Say what about, for whom, how long'),
      words: t('做一份 10 页的演示稿，主题是', 'Make a 10-slide deck about '),
    },
    {
      taskId: 'check',
      send: true,
      label: t('检查演示稿', 'Check the deck'),
      description: t('找出问题，先不修改', 'Finds problems, changes nothing'),
      words: t(
        '检查这份演示稿：哪里不清楚、前后不一致，或有错误？先不要修改。',
        'Check this deck: what is unclear, inconsistent or wrong? Don’t change anything yet.',
      ),
    },
  ];
}

/** So are Excel's, where it can work on the whole workbook. */
function bookStarters(): Starter[] {
  return [
    {
      taskId: 'clean',
      send: true,
      label: t('整理这张表', 'Clean up this sheet'),
      description: t('统一写法和格式，删除重复行', 'Labels, formats, repeated rows'),
      words: t(
        '整理这张表：统一写法、日期和数字格式，删除重复行和空行。',
        'Clean up this sheet: fix labels, dates and number formats, and remove repeated and empty rows.',
      ),
    },
    {
      taskId: 'summary',
      send: false,
      label: t('汇总并画图…', 'Sum up and chart…'),
      description: t('按部门、按月或按产品', 'By region, month or product'),
      words: t('放到新工作表并画一张图：按', 'On a new sheet, with a chart: sum up by '),
    },
    {
      taskId: 'plan',
      send: false,
      label: t('新建一张表…', 'Make a new sheet…'),
      description: t('预算、台账、计划，带公式', 'A budget, a list or a plan, with formulas'),
      words: t('新建一张带公式和合计的表：', 'Make a new sheet with formulas and totals: '),
    },
    {
      taskId: 'findings',
      send: true,
      label: t('这些数据说明什么？', 'What does this data say?'),
      description: t('找出重点和异常，先不修改', 'Main points and outliers, no changes'),
      words: t(
        '这些数据说明什么？列出最重要的几点和异常，先不要修改。',
        'What does this data say? List the main points and anything unusual. Don’t change anything yet.',
      ),
    },
  ];
}

function startersFor(host: HostKind, language: UiLanguage, chats: boolean): Starter[] {
  if (host === 'powerpoint') return deckStarters();
  if (host === 'excel' && chats) return bookStarters();
  // 对话… comes last: a question without the document.
  return [...hostStarters(host, language), { taskId: 'chat', send: false }];
}

function hostStarters(host: HostKind, language: UiLanguage): Starter[] {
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

/** A starter's words: its action's name, with … when it waits for the request to be typed. */
export function starterLabel(task: TaskSpec, waits: boolean): string {
  return waits ? `${task.label}…` : task.label;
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
  improve: DesignIdeas,
  slide: SlideEdit,
  new: Slides,
  check: Search,
  clean: Pencil,
  summary: Trending,
  plan: TableAdd,
  findings: Search,
  chat: MessageCircle,
};

/** How to begin, over the starters. */
function heading(host: HostKind, chats: boolean): string {
  if (host === 'excel' && chats)
    return t('要对这个工作簿做什么？', 'What should happen in this workbook?');
  if (host === 'excel')
    return t('选中数据，然后提问或输入要求', 'Select data, then say what you want');
  if (host === 'powerpoint') return t('要怎么改这份演示稿？', 'What should change in this deck?');
  return t('选中文字，然后输入要求', 'Select text, then say what you want');
}

/**
 * The ways to begin, shown while the conversation is empty: one row each, with a few words on
 * what it does where they fit. A note that doesn't fit leaves its row whole (assistant.css);
 * it still describes the button.
 */
export function Starters({
  host,
  chats = host === 'powerpoint',
  language,
  onStart,
  disabled,
}: {
  host: HostKind;
  /** The box is a conversation about the whole file. */
  chats?: boolean;
  language: UiLanguage;
  onStart: (start: Start) => void;
  disabled: boolean;
}) {
  const id = useId();
  const tasks = assistantTasks(host);
  return (
    <section className="assistant-starters" aria-labelledby={`${id}-title`}>
      <h2 id={`${id}-title`} className="assistant-starters-title">
        {heading(host, chats)}
      </h2>
      <ul>
        {startersFor(host, language, chats).map(({ label, description, ...start }) => {
          const task = tasks.find((item) => item.id === start.taskId);
          const TaskIcon = ICONS[start.taskId];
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
                  {label ?? starterLabel(task!, !start.send)}
                </span>
                <span
                  id={`${id}-${start.taskId}-description`}
                  className="assistant-starter-description"
                >
                  {description ?? task!.description}
                </span>
              </button>
            </li>
          );
        })}
      </ul>
    </section>
  );
}
