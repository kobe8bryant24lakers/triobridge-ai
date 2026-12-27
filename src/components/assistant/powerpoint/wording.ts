import { officeUiMessages } from '../../../office/ui-messages';
import type { PresentationAccess } from '../../../presentation/types';

/**
 * Reading slides, Apply and insert are shared with More tools, whose refusals send you to its
 * Read step. The box has none: Send reads the slides. So the box words those refusals for
 * itself, where it calls them, and the bridges keep More tools' wording.
 */
type Step = 'send' | 'insert';

const CHANGED = '文档、选区或内容已变化。请重新选中内容后再发送。';
const DELETED = '目标页面已经删除，请重新读取。';
const NOT_INSERTED = '演示稿或插入位置已变化，尚未插入。请检查页面后再试。';

/** Read and Apply happen on Send, so these ask for the slides and Send again. */
const SEND: Readonly<Record<string, string>> = {
  // The slides a proposal was made from, in the task pane, on Mac and on Windows.
  '页面或内容已变化，尚未应用改动。请重新读取并生成方案。':
    '页面或内容已变化，尚未应用改动。请重新选中页面后再发送。',
  [DELETED]: '目标页面已经删除。请重新选中页面后再发送。',
  // The presentation, on Mac and on Windows.
  '文档、选区或内容已发生变化。请重新读取并确认写入位置。': CHANGED,
  '文档、选区或内容已变化，请重新读取。': CHANGED,
  // The workbench no longer holds the slides read on Send.
  '写入位置已过期，请重新读取。': '写入位置已过期。请重新选中内容后再发送。',
  // A text box too long to read, on Mac.
  '选区文字过长，请缩小选区再读取。': '选区文字过长。请缩小选区后再发送。',
};

/**
 * The deck and chart cards insert where they read just before, so these say nothing was
 * inserted and to try again. Sending again would make a new deck.
 */
const INSERT: Readonly<Record<string, string>> = {
  '文档、选区或内容已发生变化。请重新读取并确认写入位置。': NOT_INSERTED,
  '文档、选区或内容已变化，请重新读取。': NOT_INSERTED,
  '写入位置已过期，请重新读取。': NOT_INSERTED,
  '目标页面已经改变，请重新读取。': NOT_INSERTED,
};

/**
 * The task pane's Apply that may have written part of its changes. It is thrown in the UI's
 * language with why appended, so it is reworded in place, in that language.
 */
const PARTIAL: readonly (readonly [string, string])[] = [
  [
    'Office 可能已应用部分改动，尚未确认全部成功。请检查页面，使用 Office 撤销或打开原稿备份；重新读取后再操作。',
    'Office 可能已应用部分改动，尚未确认全部成功。请检查页面，使用 Office 撤销或打开原稿备份，再重新选中页面后发送。',
  ],
  [
    'Some changes may have been applied. Check the slides, use Undo or restore a backup, and read the presentation again before retrying.',
    'Some changes may have been applied. Check the slides, use Undo or restore a backup, then select the slides again and send.',
  ],
];

/**
 * The box's wording for a PowerPoint refusal from a read or Apply (`send`) or an insert, or
 * the message as it is. A refusal Office.js throws in English is matched too; what it becomes
 * is translated when shown.
 */
export function boxWording(message: string, step: Step): string {
  const table = step === 'send' ? SEND : INSERT;
  for (const [from, to] of Object.entries(table))
    if (message === from || message === officeUiMessages[from]) return to;
  if (step === 'send') {
    for (const [from, to] of PARTIAL) {
      if (!message.startsWith(from)) continue;
      const detail = message.slice(from.length);
      // Verification can find a deleted slide. Keep the reason without a second instruction.
      if (detail === ` ${DELETED}`) return `${to} 目标页面已经删除。`;
      if (detail === ` ${officeUiMessages[DELETED]}`) return `${to} The target slide was deleted.`;
      return to + detail;
    }
  }
  return message;
}

/** PowerPoint as the box uses it: the same calls and results, with refusals worded for the box. */
export function boxPresentation(access: PresentationAccess): PresentationAccess {
  async function worded<T>(step: Step, work: () => Promise<T>): Promise<T> {
    try {
      return await work();
    } catch (error) {
      if (!(error instanceof Error)) throw error;
      const message = boxWording(error.message, step);
      throw message === error.message ? error : new Error(message);
    }
  }
  type SameDocument = NonNullable<PresentationAccess['sameDocument']>;
  type Details = NonNullable<PresentationAccess['details']>;
  type Focus = NonNullable<PresentationAccess['focus']>;
  type Remove = NonNullable<PresentationAccess['remove']>;
  type Complete = NonNullable<PresentationAccess['complete']>;
  return {
    capabilities: access.capabilities,
    read: (...args) => worded('send', () => access.read(...args)),
    apply: (...args) => worded('send', () => access.apply(...args)),
    prepareInsert: (...args) => worded('insert', () => access.prepareInsert(...args)),
    insert: (...args) => worded('insert', () => access.insert(...args)),
    create: (...args) => access.create(...args),
    thumbnail: (...args) => access.thumbnail(...args),
    backup: () => access.backup(),
    // What PowerPoint can't do here, the box can't either.
    ...(access.sameDocument && {
      sameDocument: (...args: Parameters<SameDocument>) => access.sameDocument!(...args),
    }),
    ...(access.details && {
      details: (...args: Parameters<Details>) => access.details!(...args),
    }),
    ...(access.focus && { focus: (...args: Parameters<Focus>) => access.focus!(...args) }),
    ...(access.remove && {
      remove: (...args: Parameters<Remove>) => access.remove!(...args),
    }),
    ...(access.overview && { overview: () => worded('send', () => access.overview!()) }),
    ...(access.complete && {
      complete: (...args: Parameters<Complete>) => worded('send', () => access.complete!(...args)),
    }),
  };
}
