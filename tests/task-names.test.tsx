import { createHash } from 'node:crypto';
import { act, render, screen, within } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { pptActions } from '../src/components/assistant/powerpoint/actions';
import { Starters } from '../src/components/assistant/Starters';
import { assistantTasks, buildMessages } from '../src/core/tasks';
import type { HostKind, TaskSpec } from '../src/core/types';
import { setUiLanguage, type UiLanguage } from '../src/i18n';

const HOSTS: HostKind[] = ['word', 'excel', 'powerpoint'];
const LANGUAGES: UiLanguage[] = ['zh-CN', 'en'];
/** What the action menu lists in each app: the text tasks, and PowerPoint's cards. */
const actions = (host: HostKind): TaskSpec[] =>
  host === 'powerpoint' ? pptActions() : assistantTasks(host);

// The name each action shows in the starters, the action menu, the message and 换成….
const NAMES: Record<HostKind, Record<string, [string, string]>> = {
  word: {
    rewrite: ['改写润色', 'Rewrite'],
    summarize: ['提炼摘要', 'Summarize'],
    translate: ['翻译', 'Translate'],
    generate: ['起草内容', 'Draft'],
    report: ['写报告', 'Report'],
    ask: ['提问', 'Ask'],
    chat: ['对话', 'Chat'],
  },
  excel: {
    formula: ['写公式', 'Formula'],
    explain: ['解释公式', 'Explain a formula'],
    ask: ['提问', 'Ask'],
    analyze: ['分析数据', 'Analyze data'],
    table: ['新建表格', 'Create a table'],
    chat: ['对话', 'Chat'],
  },
  powerpoint: {
    deck: ['做一份 PPT', 'Make a deck'],
    slides: ['修改选中的页', 'Change selected slides'],
    redesign: ['重做选中的页', 'Redesign selected slides'],
    outline: ['演示大纲', 'Presentation outline'],
    rewrite: ['改写文案', 'Rewrite slide text'],
    organize: ['整理要点', 'Organize key points'],
    ask: ['提问', 'Ask'],
    chat: ['对话', 'Chat'],
    chart: ['数据图表', 'Chart'],
  },
};

// The names the model was sent before the labels changed. They are part of the tuned prompts.
const PROMPT_NAMES: Record<HostKind, Record<string, [string, string]>> = {
  word: {
    ...NAMES.word,
    translate: ['翻译文本', 'Translate'],
    report: ['结构化报告', 'Structured Report'],
  },
  excel: {
    ...NAMES.excel,
    formula: ['生成公式', 'Generate Formula'],
    explain: ['解释公式', 'Explain a Formula'],
    analyze: ['分析建议', 'Analyze Data'],
    table: ['创建数据表', 'Create a Table'],
  },
  powerpoint: {
    ...NAMES.powerpoint,
    outline: ['演示大纲', 'Presentation Outline'],
    rewrite: ['改写文案', 'Rewrite Slide Text'],
    organize: ['整理要点', 'Organize Key Points'],
  },
};
// SHA-256 of every text task's messages as v0.17.4 (5b94521) built them.
const PROMPTS: Record<UiLanguage, string> = {
  'zh-CN': '15b6787bba53db2b352cbb4bc562a99d382427744c1f59db185b409dee4f8930',
  en: '2078c16836a0de477bf0e546d12e7fe02915fe1becf6bbe7d88e4f6c0322b145',
};

afterEach(() => act(() => setUiLanguage('zh-CN')));

describe.each(LANGUAGES)('actions in %s', (language) => {
  const at = language === 'en' ? 1 : 0;

  it.each(HOSTS)('%s: each action has the one name', (host) => {
    setUiLanguage(language);
    expect(Object.fromEntries(actions(host).map(({ id, label }) => [id, label]))).toEqual(
      Object.fromEntries(Object.entries(NAMES[host]).map(([id, names]) => [id, names[at]])),
    );
  });

  it.each(HOSTS)('%s: a starter carries its action’s name, and … when it needs words', (host) => {
    setUiLanguage(language);
    const onStart = vi.fn();
    render(<Starters host={host} language={language} onStart={onStart} disabled={false} />);
    const buttons = within(screen.getByRole('list')).getAllByRole('button');
    expect(buttons.length).toBeGreaterThan(2);
    for (const button of buttons) {
      onStart.mockClear();
      act(() => button.click());
      const { taskId, send } = onStart.mock.calls[0][0] as { taskId: string; send: boolean };
      const name = NAMES[host][taskId][at];
      // The translation says which way it goes; 修改 and 重做选中的页 already say what they work on.
      const expected =
        taskId === 'translate'
          ? { 'zh-CN': '翻译成英文', en: 'Translate to Chinese' }[language]
          : send || ['slides', 'redesign'].includes(taskId)
            ? name
            : `${name}…`;
      expect(button).toHaveAccessibleName(expected);
      expect(button).toHaveAccessibleDescription(
        actions(host).find((task) => task.id === taskId)!.description,
      );
    }
  });

  it('sends the model what it always was: the names, and every other word', () => {
    setUiLanguage(language);
    const built = HOSTS.map((host) =>
      assistantTasks(host).map((task) => [
        task.id,
        buildMessages(task, '原文 source', '要求 request', '英语'),
      ]),
    );
    const names = built.map((tasks) =>
      Object.fromEntries(
        tasks.map(([id, messages]) => [
          id,
          JSON.parse(String((messages as { content: string }[])[1].content)).task,
        ]),
      ),
    );
    expect(names).toEqual(
      HOSTS.map((host) =>
        Object.fromEntries(assistantTasks(host).map(({ id }) => [id, PROMPT_NAMES[host][id][at]])),
      ),
    );
    expect(createHash('sha256').update(JSON.stringify(built)).digest('hex')).toBe(
      PROMPTS[language],
    );
  });
});

it('English names take sentence case', () => {
  setUiLanguage('en');
  const labels = HOSTS.flatMap(actions).map(({ label }) => label);
  expect(labels.filter((label) => / [A-Z][a-z]/.test(label))).toEqual([]);
});
