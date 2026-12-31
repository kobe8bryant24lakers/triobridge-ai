// Requests people make of an assistant in Word, five of them from OpenAI's own pages about theirs.
// Each goes the whole way, in the pane and in the separate window: what the model is told holds
// what it needs, an answer in the form it is asked for is carried out as it stands, and Undo takes
// it back. What a model makes of a request can't be tested here; a script answers as the rules say.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocTurn } from '../src/agent/doc/turn';
import type { ChatMessage } from '../src/core/types';
import type { Given, MemoryDocument } from '../src/document/memory';
import { createDocumentAccess } from '../src/office/document';
import { documentWith, textsOf } from './helpers/document';
import { textOf } from './helpers/doc-talk';
import { windowOnDocument } from './helpers/window';
import { wordWith } from './helpers/word-js';

afterEach(() => vi.unstubAllGlobals());

interface Case {
  words: string;
  document: Given[];
  /** What the model has to have been shown, for each of its answers. */
  shown: string[][];
  answers: object[];
  /** The kinds of changes that are made. */
  done: string[];
  check?: (doc: MemoryDocument, turn: DocTurn) => void;
}
const lease: Given[] = [
  { text: 'Lease agreement', style: 'title' },
  '# 1. Parties',
  'This agreement is between Hausmann GmbH (the “Landlord”) and Ms. Okafor (the “Tenant”).',
  '# 2. Rent',
  'The Tenant pays a rent of 1,450 euros by the third working day of each month. The lessee bears the the costs of heating.',
  '# 3. Renewal',
  'The agreement renews by one year each time, unless it is ended three months before.',
  '# 4. Termination',
  'The Landlord may end the agreement with a notice of six months. Repairs are done within a reasonable time.',
];
const cases: Case[] = [
  {
    words: 'Proofread this document for unclear language and inconsistent terminology.',
    document: lease,
    shown: [['WORDS TWICE: ¶5 (the the)', '¶9 The Landlord may end', 'written as tracked changes']],
    answers: [
      {
        think: 'One word comes twice, the Tenant is also called the lessee, and one term is vague.',
        say: 'I corrected a repeated word and “the lessee”, who is the Tenant everywhere else. “A reasonable time” can be read in more than one way, so there is a comment on it (¶9).',
        changes: [
          { op: 'edit', p: 5, find: 'the the costs', with: 'the costs' },
          { op: 'replace', find: 'The lessee', with: 'The Tenant' },
          {
            op: 'comment',
            p: 9,
            on: 'a reasonable time',
            text: 'How long is that? Say so in days.',
          },
        ],
      },
    ],
    done: ['words', 'words', 'comment'],
    check: (doc) => {
      expect(textsOf(doc)[4]).toBe(
        'The Tenant pays a rent of 1,450 euros by the third working day of each month. The Tenant bears the costs of heating.',
      );
      // Only the words that are wrong are marked.
      expect(doc.markup(5)).toMatch(/The \[-lessee-\]\[\+Tenant\+\] bears/);
      expect(doc.info().comments).toMatchObject([{ at: 9, on: 'a reasonable time' }]);
    },
  },
  {
    words: 'Write an executive summary at the top.',
    document: lease,
    shown: [['¶1 (Title) Lease agreement', '1,450 euros', 'notice of six months']],
    answers: [
      {
        think: 'A summary goes after the title, with the rent, the term and the notice.',
        say: 'The summary is right after the title. All figures come from the agreement.',
        changes: [
          {
            ...{ op: 'insert', after: 1 },
            text: '# Summary\n\nHausmann GmbH lets to Ms. Okafor for **1,450 euros** a month.\n\n- It renews by one year each time.\n- The Landlord’s notice is six months.',
          },
        ],
      },
    ],
    done: ['add'],
    check: (doc) => {
      const { paragraphs } = doc.info();
      expect(
        paragraphs.slice(1, 6).map(({ text, level, item }) => [text, level, item?.sign]),
      ).toEqual([
        ['Summary', 1, undefined],
        ['Hausmann GmbH lets to Ms. Okafor for 1,450 euros a month.', undefined, undefined],
        ['It renews by one year each time.', undefined, '•'],
        ['The Landlord’s notice is six months.', undefined, '•'],
        ['1. Parties', 1, undefined],
      ]);
      expect(doc.partsAt(3).find(({ look }) => look?.bold)?.text).toBe('1,450 euros');
    },
  },
  {
    words: 'Adjust the headings, numbering and formatting.',
    document: [
      { text: 'Operating rules', style: 'title' },
      { text: '1. Opening hours', look: { bold: true, size: 14 } },
      'The shop opens at nine and closes at six.',
      '## 3. Cash',
      'The till is counted every evening.',
      '- by the person who closes',
      { text: 'Then it is locked away.', look: { font: 'Arial', size: 9 } },
      '## 4. Keys',
      'Two people have keys.',
      'They keep them with them.',
    ],
    shown: [
      [
        ...['MEANT AS HEADINGS, BUT PLAIN TEXT: ¶2', 'NUMBERS OUT OF ORDER: ¶4'],
        'LOOKS UNLIKE THE OTHERS: ¶7',
      ],
    ],
    answers: [
      {
        think:
          'One heading is only bold text, the numbers skip two, and one paragraph looks unlike the rest.',
        say: 'All headings have one level and run from 1 to 3 now, and the paragraph in another font looks like the others.',
        changes: [
          { op: 'style', p: 2, style: 'Heading 2' },
          { op: 'renumber' },
          { op: 'format', p: 7, like: 'most' },
        ],
      },
    ],
    done: ['dress', 'words', 'dress'],
    check: (doc) => {
      const { paragraphs } = doc.info();
      expect(
        paragraphs.filter(({ level }) => level).map(({ text, level }) => [text, level]),
      ).toEqual([
        ['1. Opening hours', 2],
        ['2. Cash', 2],
        ['3. Keys', 2],
      ]);
      expect(paragraphs[6].look).toMatchObject({ font: paragraphs[8].look.font, size: 11 });
    },
  },
  {
    words: 'Compare the renewal and termination clauses and list questions for legal.',
    document: lease,
    shown: [['¶7 The agreement renews by one year', 'This is a question. Answer it in say']],
    answers: [
      {
        think: 'You want a comparison and questions to ask, and not a change of the text.',
        say: '**Renewal (¶7):** by one year each time, unless ended three months before.\n**Termination (¶9):** the Landlord’s notice is six months.\n\nQuestions for legal:\n1. Three months in ¶7, six in ¶9: which one holds at the end of a year?\n2. May the Tenant end the agreement, too?',
        changes: [],
      },
    ],
    done: [],
    check: (_, turn) => expect(turn.state.say).toContain('Questions for legal'),
  },
  {
    words: 'Organize this operating plan into goals, owners and milestones.',
    document: [
      { text: 'Operating plan 2027', style: 'title' },
      'We want two new shops. Ann looks for a place in the north and has a lease by March.',
      'Ben hires the staff, twelve people, by May. Opening is in June.',
    ],
    shown: [['¶2 We want two new shops', '¶3 Ben hires the staff, twelve people']],
    answers: [
      {
        think:
          'Two paragraphs mix goals, people and dates. A goal and a table show who does what by when.',
        say: 'The plan is a goal and a table of milestones with their owners now. The opening in June has no owner, so I left that open.',
        changes: [
          {
            ...{ op: 'insert', after: 1 },
            text: '# Goals\n\nTwo new shops.\n\n# Milestones\n\n| Milestone | Owner | Due |\n| --- | --- | --- |\n| A place in the north has a lease | Ann | March |\n| Twelve people are hired | Ben | May |\n| Opening | [owner] | June |',
          },
          { op: 'delete', p: '2-3' },
        ],
      },
    ],
    done: ['add', 'remove'],
    check: (doc) => {
      expect(doc.info().tables).toEqual([{ rows: 4, columns: 3, header: true }]);
      expect(doc.tableTexts(1)[2]).toEqual(['Twelve people are hired', 'Ben', 'May']);
      expect(textsOf(doc).join(' ')).not.toContain('looks for a place');
    },
  },
  {
    words: '检查全文的错别字和前后不一致的术语',
    document: [
      { text: '服务协议', style: 'title' },
      '本协议由甲方和乙方签定,自签字之日起生效。',
      '甲方应在收到发票后的的30日内付款。',
      '乙方提供登陆账号，并保证帐号安全。',
    ],
    shown: [['WORDS TWICE: ¶3', '¶4 乙方提供登陆账号', '检查全文的错别字']],
    answers: [
      {
        think: '你要改正错别字和统一术语，其他内容不动。',
        say: '改正了“签定”“登陆”和一个重复的“的”，“帐号”统一成“账号”，半角逗号改成全角。',
        changes: [
          { op: 'edit', p: 2, find: '签定,自', with: '签订，自' },
          { op: 'edit', p: 3, find: '后的的', with: '后的' },
          { op: 'edit', p: 4, find: '登陆账号', with: '登录账号' },
          { op: 'replace', find: '帐号', with: '账号' },
        ],
      },
    ],
    done: ['words', 'words', 'words', 'words'],
    check: (doc) => {
      expect(textsOf(doc).slice(1)).toEqual([
        '本协议由甲方和乙方签订，自签字之日起生效。',
        '甲方应在收到发票后的30日内付款。',
        '乙方提供登录账号，并保证账号安全。',
      ]);
      expect(doc.markup(4)).toBe('乙方提供登[-陆-][+录+]账号，并保证[-帐-][+账+]号安全。');
    },
  },
  {
    words: '把所有“客户”改成“用户”，并统一标题格式',
    document: [
      { text: '客户服务手册', style: 'title' },
      '# 客户登录',
      '客户在客户端输入密码。',
      { text: '客户反馈', look: { bold: true, size: 15 } },
      '客户可以随时反馈，客服在一天内回复。',
    ],
    shown: [['“客户”: ¶1–¶5', 'MEANT AS HEADINGS, BUT PLAIN TEXT: ¶4']],
    answers: [
      {
        think: '“客户”要全部换掉，但“客户端”是另一个词；还有一行标题只是加粗的文字。',
        say: '“客户”都改成了“用户”，“客户端”没有动。“用户反馈”现在也是一级标题。',
        changes: [
          { op: 'replace', find: '客户', with: '用户', except: ['客户端'] },
          { op: 'style', p: 4, style: 'Heading 1' },
        ],
      },
    ],
    done: ['words', 'dress'],
    check: (doc) => {
      expect(textsOf(doc)).toEqual([
        ...['用户服务手册', '用户登录', '用户在客户端输入密码。', '用户反馈'],
        '用户可以随时反馈，客服在一天内回复。',
      ]);
      const [, first, , second] = doc.info().paragraphs;
      expect([second.level, second.look.size]).toEqual([1, first.look.size]);
    },
  },
  {
    words: '在开头加一段摘要',
    document: [
      { text: '三月工作报告', style: 'title' },
      '# 进展',
      '三月签约 12 家门店，收入 86 万元，比二月多 9%。',
      '# 问题',
      '两家门店的装修推迟到五月。',
    ],
    shown: [['¶3 三月签约 12 家门店']],
    answers: [
      {
        think: '摘要放在标题后面，用原文的数字。',
        say: '摘要加在标题后面，数字都来自原文。',
        changes: [
          {
            ...{ op: 'insert', after: 1 },
            text: '# 摘要\n\n三月签约 12 家门店，收入 86 万元，比二月增长 9%。两家门店的装修推迟到五月。',
          },
        ],
      },
    ],
    done: ['add'],
    check: (doc) => {
      const { paragraphs } = doc.info();
      expect(paragraphs[1]).toMatchObject({ text: '摘要', level: 1, tracked: true });
      expect(paragraphs[2].look).toEqual(paragraphs[4].look);
    },
  },
];

describe.each(['pane', 'separate window'])('requests in Word, in the %s', (where) => {
  it.each(cases)('$words', async ({ words, document, answers, done, check, ...own }) => {
    const doc = documentWith(document);
    const { id: _, selected: __, ...before } = doc.info();
    if (where === 'pane') wordWith(doc);
    const access =
      where === 'pane' ? createDocumentAccess()! : windowOnDocument(doc, { atOnce: 3 }).access;
    const asked: ChatMessage[][] = [];
    const turn = new DocTurn({
      ...{ words, automatic: true, track: true, access, turns: [] },
      context: { materials: [], includeImages: false },
      request: async (messages) => {
        asked.push(messages);
        return JSON.stringify(answers[asked.length - 1]);
      },
      onChange: () => undefined,
    });
    await turn.run(new AbortController().signal);
    // Nothing had to be corrected, and nothing waits.
    expect(asked).toHaveLength(answers.length);
    expect(turn.state).toMatchObject({ phase: 'done', issues: [] });
    expect(turn.state.proposal).toBeUndefined();
    expect(turn.state.steps.map(({ kind }) => kind)).not.toContain('returned');
    expect(turn.state.omitted.map((note) => note())).toEqual([]);
    own.shown.forEach((all, i) => {
      const told = textOf(asked[i][asked[i].length - 1]);
      for (const one of all) expect(told).toContain(one);
    });
    const made = turn.state.rounds.flatMap(({ changes }) => changes);
    expect(made.map(({ kind }) => kind)).toEqual(done);
    check?.(doc, turn);
    // All of it is tracked, and goes with Undo.
    expect(turn.canUndo).toBe(done.length > 0);
    expect(doc.info().tracked > 0).toBe(done.length > 0);
    if (done.length) await turn.undo();
    const { id: ___, selected: ____, ...after } = doc.info();
    expect(after).toEqual(before);
  });
});
