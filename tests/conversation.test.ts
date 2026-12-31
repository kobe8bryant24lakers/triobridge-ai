import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  checkAnswer,
  generalInstruction,
  generalMessages,
  MAX_ANSWER_LENGTH,
  MAX_ASK_HISTORY_PAIRS,
  MAX_HISTORY_LENGTH,
  nextHistory,
  withHistory,
  type AskTurn,
} from '../src/core/conversation';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import * as capability from '../src/core/local-capability';
import { setUiLanguage } from '../src/i18n';
import { MODEL_PRESETS } from '../src/core/model-presets';
import type { ChatMessage, ModelProfile, SharedModelProfile } from '../src/core/types';

describe("the general path's guidance", () => {
  it('says where earlier conversations are', () => {
    const zh = generalInstruction('word', 'zh-CN');
    expect(zh).toContain('对话只保留在这台电脑上');
    expect(zh).toContain('「历史对话」');
    const en = generalInstruction('word', 'en');
    expect(en).toContain('conversations are kept on this computer only');
    expect(en).toContain('Conversation history, in the ⋯ menu or the top bar');
  });

  it("describes the box's pages and language button, and no Chat page", () => {
    const zh = generalInstruction('word', 'zh-CN');
    for (const text of ['「设置」', '「指南」', '文A', '「返回工作台」'])
      expect(zh).toContain(text);
    const en = generalInstruction('word', 'en');
    for (const text of ['Settings', 'Guide', '文A', 'Back to workbench'])
      expect(en).toContain(text);
    for (const text of [zh, en])
      expect(text).not.toMatch(
        /对话模式|「对话」「设置」|分别保留历史|Chat page|Workbench, Chat|separate histories/,
      );
  });

  it('says nothing from the document came with the question, and nothing is written without a click', () => {
    const zh = generalInstruction('word', 'zh-CN');
    expect(zh).toContain('这个问题没有附带文档内容');
    expect(zh).toContain('点写入按钮才会写入');
    expect(zh).not.toContain('没有读取或编辑文档的工具');
    const en = generalInstruction('word', 'en');
    expect(en).toContain('Nothing from the document was sent with this question');
    expect(en).toContain('nothing is written until');
    expect(en).not.toContain('no document reading or editing tools');
  });

  it('describes asking in the box: with a selection, without one, Chat and follow-ups', () => {
    const zh = generalInstruction('word', 'zh-CN');
    for (const text of ['根据选中的内容回答', '「对话」不读取文档', '「追问」'])
      expect(zh).toContain(text);
    const en = generalInstruction('word', 'en');
    for (const text of ['the answer comes from it', 'Chat never reads the document', 'Follow up'])
      expect(en).toContain(text);
  });

  it('knows that Word has one conversation about the whole document', () => {
    const zh = generalInstruction('excel', 'zh-CN');
    for (const text of [
      'Word 里是关于整篇文档的一段对话',
      '写成 Word 的修订',
      '「只看选中的文字」',
      '页眉、页脚、脚注和图片不发送',
      '较旧的 Word 不支持这段对话',
    ])
      expect(zh).toContain(text);
    const en = generalInstruction('excel', 'en');
    for (const text of [
      'Word has one conversation about the whole document',
      'written as Word’s tracked changes',
      'Selected text only',
      'headers, footers, footnotes and pictures are not sent',
      'Older versions of Word',
    ])
      expect(en).toContain(text);
  });

  it('knows that Excel has one conversation about the whole workbook', () => {
    const zh = generalInstruction('word', 'zh-CN');
    for (const text of [
      'Excel 里是关于整个工作簿的一段对话',
      '在本机按全部行计算',
      '「只看选中的单元格」',
      '「写公式…」和「新建表格…」',
      '整个工作簿',
    ])
      expect(zh).toContain(text);
    const en = generalInstruction('word', 'en');
    for (const text of [
      'Excel has one conversation about the whole workbook',
      'worked out on this computer from all rows',
      'Selected cells only',
      'Formula… and Create a table…',
    ])
      expect(en).toContain(text);
    // Nothing is left of the box that needed a selection.
    expect(zh + en).not.toMatch(/Word 和 Excel 只有一个输入框|Word and Excel have one request box/);
  });

  it('describes Word’s request box: Send reads the selection, a click writes', () => {
    const zh = generalInstruction('word', 'zh-CN');
    expect(zh).toContain('点「发送」时才读取选区');
    expect(zh).toContain('点卡片上的写入按钮即直接写入');
    expect(zh).not.toContain('工作台」中');
    const en = generalInstruction('word', 'en');
    expect(en).toContain('Send reads the selection');
    expect(en).toContain("the card's write button writes it at once");
    expect(en).not.toContain('In the Workbench');
  });

  it('knows that PowerPoint has one conversation that decides, its two modes and Undo', () => {
    const zh = generalInstruction('word', 'zh-CN');
    expect(zh).toContain('自己决定怎么做');
    for (const name of ['「先问我」', '「自动编辑」', '「撤销」']) expect(zh).toContain(name);
    expect(zh).toContain('每次发送都会把整份演示稿的文字和版面发送给模型');
    const en = generalInstruction('word', 'en');
    expect(en).toContain('decides by itself');
    for (const name of ['Ask first', 'Auto-edit', 'Undo']) expect(en).toContain(name);
    expect(en).toContain('Each request sends the text and layout of the whole deck to the model');
  });

  it("names PowerPoint's tools in +", () => {
    const zh = generalInstruction('powerpoint', 'zh-CN');
    for (const name of ['「做一份 PPT」', '「修改选中的页」', '「重做选中的页」', '「更多工具…」'])
      expect(zh).toContain(name);
    expect(zh).not.toMatch(/PPT 工作模式|素材生成|「编辑对话」/);
    const en = generalInstruction('powerpoint', 'en');
    for (const name of [
      'Make a deck',
      'Change selected slides',
      'Redesign selected slides',
      'More tools…',
    ])
      expect(en).toContain(name);
    expect(en).not.toMatch(/Create from Files|PPT work mode|Editing conversation/);
  });

  it.each(['zh-CN', 'en'] as const)(
    'keeps the model settings, the shared edition and planning help in %s',
    (language) => {
      const text = generalInstruction('powerpoint', language);
      for (const fact of ['OpenAI', 'Anthropic', language === 'en' ? 'Model Settings' : '模型设置'])
        expect(text).toContain(fact);
      expect(text).toContain(language === 'en' ? 'audience' : '受众');
      expect(text).toContain(
        language === 'en'
          ? 'General questions do not need to relate to Office'
          : '普通问题不必与 Office 有关',
      );
    },
  );

  it.each([
    ['zh-CN', ['本机模型', '其他兼容服务', '高级设置', '连接并开始', '连接并保存']],
    ['en', ['Local model', 'Another service', 'Advanced', 'Connect and start', 'Connect and save']],
  ] as const)('names the services and buttons of the settings page in %s', (language, names) => {
    setUiLanguage(language);
    try {
      const text = generalInstruction('word', language);
      for (const name of [...MODEL_PRESETS.map((preset) => preset.name), ...names])
        expect(text).toContain(name);
    } finally {
      setUiLanguage('zh-CN');
    }
  });

  it("ends with the current app's name", () => {
    expect(generalInstruction('powerpoint', 'zh-CN').endsWith('当前 Office 应用: PowerPoint')).toBe(
      true,
    );
    expect(generalInstruction('excel', 'en').endsWith('Current Office app: Excel')).toBe(true);
  });
});

describe('general questions and follow-ups', () => {
  // Questions of three characters (Q10–Q99), so a pair's length is easy to count.
  const pair = (n: number, size = 10): AskTurn => ({ question: `Q${n}`, answer: 'a'.repeat(size) });

  it('generalMessages sends the guidance, the earlier pairs, then the question', () => {
    expect(
      generalMessages('word', ' 还有呢？ ', [{ question: 'Q1', answer: 'A1' }], 'zh-CN'),
    ).toEqual([
      { role: 'system', content: generalInstruction('word', 'zh-CN') },
      { role: 'user', content: 'Q1' },
      { role: 'assistant', content: 'A1' },
      { role: 'user', content: '还有呢？' },
    ]);
  });

  it('generalMessages refuses an empty question or one over 4,000 characters', () => {
    expect(() => generalMessages('word', '  ')).toThrow('请先输入问题。');
    expect(() => generalMessages('word', 'x'.repeat(4_001))).toThrow('问题超过 4,000 字符');
    setUiLanguage('en');
    expect(() => generalMessages('word', 'x'.repeat(4_001))).toThrow(
      'Your question exceeds 4,000 characters',
    );
  });

  it('withHistory puts the pairs between the system prompt and the request', () => {
    const base: ChatMessage[] = [
      { role: 'system', content: 'S' },
      { role: 'user', content: '{"instruction":"Q3"}' },
    ];
    expect(withHistory(base, [pair(10), pair(11)])).toEqual([
      base[0],
      { role: 'user', content: 'Q10' },
      { role: 'assistant', content: pair(10).answer },
      { role: 'user', content: 'Q11' },
      { role: 'assistant', content: pair(11).answer },
      base[1],
    ]);
  });

  it('withHistory leaves a request without history as it was', () => {
    const base: ChatMessage[] = [
      { role: 'system', content: 'S' },
      { role: 'user', content: 'Q' },
    ];
    expect(withHistory(base)).toEqual(base);
    expect(withHistory(base, [])).toEqual(base);
  });

  it('nextHistory keeps the newest whole pairs within 7 and 100,000 characters', () => {
    const seven = Array.from({ length: 7 }, (_, n) => pair(n + 10));
    expect(nextHistory(seven, pair(17)).map((turn) => turn.question)).toEqual([
      'Q11',
      'Q12',
      'Q13',
      'Q14',
      'Q15',
      'Q16',
      'Q17',
    ]);
    // Thirty pairs of 20,000 characters each: the five newest make exactly 100,000.
    const long = Array.from({ length: 30 }, (_, n) => pair(n + 10, 19_997));
    expect(nextHistory(long, pair(40, 19_997)).map((turn) => turn.question)).toEqual([
      'Q36',
      'Q37',
      'Q38',
      'Q39',
      'Q40',
    ]);
    expect(MAX_ASK_HISTORY_PAIRS).toBe(7);
    expect(MAX_HISTORY_LENGTH).toBe(100_000);
  });

  it('nextHistory keeps the newest pair even when it alone is over the limit', () => {
    const huge = { question: 'Q', answer: 'a'.repeat(MAX_HISTORY_LENGTH + 1) };
    expect(nextHistory([pair(10)], huge)).toEqual([huge]);
  });

  it("nextHistory doesn't change the history it was given", () => {
    const history = [pair(10)];
    nextHistory(history, pair(11));
    expect(history).toEqual([pair(10)]);
  });

  it('checkAnswer refuses an answer over 100,000 characters', () => {
    expect(checkAnswer('好')).toBe('好');
    expect(checkAnswer('x'.repeat(MAX_ANSWER_LENGTH))).toHaveLength(100_000);
    expect(() => checkAnswer('x'.repeat(MAX_ANSWER_LENGTH + 1))).toThrow('回答超过 100,000 字符');
  });
});

const profile: ModelProfile = {
  ...emptyProfile(),
  name: 'Conversation model',
  baseUrl: 'https://example.test/v1',
  model: 'synthetic',
  apiKey: 'test-secret',
};
const history: AskTurn[] = [
  {
    question: '帮我整理面向新员工的 PPT 思路。',
    answer: '可以按团队介绍、工作流程和第一周安排展开。',
  },
];
const response = (content = '先介绍流程，再用一个例子说明。') =>
  Response.json({ choices: [{ message: { content }, finish_reason: 'stop' }] });

afterEach(() => {
  vi.restoreAllMocks();
  setUiLanguage('zh-CN');
});

describe('a follow-up reaches the model', () => {
  it.each(['openai', 'anthropic'] as const)(
    'as user and assistant turns in %s, without action fields',
    async (apiFormat) => {
      const answer = '{"slides":[{"title":"这是讨论中的示例","bullets":["不执行写入"]}]}';
      const fetcher = vi
        .fn()
        .mockResolvedValue(
          apiFormat === 'anthropic'
            ? Response.json({ stop_reason: 'end_turn', content: [{ type: 'text', text: answer }] })
            : response(answer),
        );
      const messages = generalMessages('word', '展开第二部分，控制在两页。', history);
      expect(await complete({ ...profile, apiFormat }, messages, undefined, fetcher)).toBe(answer);
      const [url, options] = fetcher.mock.calls[0];
      expect(url).toBe(
        apiFormat === 'anthropic'
          ? 'https://example.test/v1/messages'
          : 'https://example.test/v1/chat/completions',
      );
      const body = JSON.parse(options.body);
      expect(body.messages).toEqual(apiFormat === 'anthropic' ? messages.slice(1) : messages);
      if (apiFormat === 'anthropic') expect(body.system).toBe(generalInstruction('word'));
      expect(Object.keys(body).sort()).toEqual(
        apiFormat === 'anthropic'
          ? ['messages', 'model', 'stream', 'system']
          : ['messages', 'model', 'stream'],
      );
    },
  );

  it('through the local shared transport, unchanged', async () => {
    vi.spyOn(capability, 'getLocalCapability').mockReturnValue('test-local-capability');
    const shared: SharedModelProfile = {
      kind: 'shared',
      id: 'shared-profile',
      name: profile.name,
      baseUrl: profile.baseUrl,
      model: profile.model,
      apiFormat: 'anthropic',
      timeoutSeconds: 60,
      revision: 4,
      hasKey: true,
    };
    const fetcher = vi.fn().mockResolvedValue(response());
    const messages = generalMessages('excel', '展开第二部分，控制在两页。', history);
    await complete(shared, messages, undefined, fetcher);
    const [url, options] = fetcher.mock.calls[0];
    expect(url).toBe('/local-models/complete');
    expect(JSON.parse(options.body)).toEqual({
      profileId: shared.id,
      profileRevision: 4,
      messages,
    });
  });
});
