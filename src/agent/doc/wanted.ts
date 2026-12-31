// What a request wants, and how the changes of an answer stand to it.
import { editsBetween } from '../../document/edits';
import { termIn } from '../../document/terms';
import { hanShare } from '../../document/tidy';
import type { Paragraph } from '../../document/types';
import { tokenize } from '../../core/markup';
import { extractFigures } from '../../core/figures';
import { asksOfText, goesOn, movesBeside, namesLanguage } from '../../core/intent';
import { levelsOf, type Noticed } from '../../document/noticed';
import type { MaterialContext } from '../../presentation/types';
import type { PastTurn } from '../shared/conversation';
import { partsOf, unknownFigures } from '../shared/figures';
import type { Resolved } from './changes';
import type { DocChange } from './desk';
import { namedIn } from './map';
import { isWithin, type DocRead, type Stretch } from './read';
import { TRACKED } from './said';

/** Mistakes are to be corrected, and nothing else. */
const PROOF =
  /\bproof-?read\w*|校对|勘误|\b(?:check|correct|fix|clean up)\b[^.?!]*\b(?:mistakes?|errors?|typos?|spelling|grammar|punctuation)\b|(?:检查|核对|改正|纠正|修正|订正|找出|修改)[^。？?！!]*(?:错别?字|语病|拼写|标点|语法|错误|术语)/i;
/** It may lose something: shorter, summed up, without. */
const SHORTER =
  /缩短|精简|压缩|浓缩|简短|简洁|简练|概括|总结|提炼|摘要|删|去掉|去除|减少|一句话|[一两三]句|\b(?:short\w*|condens\w*|summar\w*|cut|trim|concise|tighten\w*|brief\w*|compress\w*|reduce|fewer|less|one sentence|in \w+ (?:words|sentences|lines))\b/i;
/** A summary that is to be written takes nothing away. */
const ADDS =
  /[加添补写做来](?:上|入|个|一[个段份句]|[^。？?！!，,]{0,8})?(?:摘要|总结|概述|小结|概要|提要|要点)|(?:插入|新增|增加|生成|起草|附上)[^。？?！!，,]{0,8}(?:摘要|总结|概述|小结|概要|提要|要点)|\b(?:add|write|insert|put|include|create|draft|give|prepare|need|want)\b[^.?!,]{0,40}\b(?:summar(?:y|ies)|overview|abstract)\b/gi;
const GONE =
  /删|去掉|去除|移除|拿掉|撤掉|不要|不需要|清除|清理|剔除|多余|重复|替换|代替|换掉|\b(?:delete|remove|drop|discard|get rid|leave out|cut|without|redundant|unnecessary|replace|instead)\b|\btake\b.{0,30}\b(?:out|away|off)\b/i;
/** All of it is meant, by its words or by what is to be done. */
const WHOLE =
  /全文|通篇|整篇|整[个份]文|全部|所有|\b(?:whole|entire|all of (?:it|the)|everything|everywhere|throughout)\b|\b(?:this|the|my|our) (?:document|text|report|contract|letter|paper|manuscript|agreement|plan)\b/i;
const THROUGH =
  /翻译|译成|改写|润色|校对|检查|统一|\b(?:translate|rewrite|proof-?read|polish|edit|revise|check|improve|simplify|make)\b/i;
/** What goes for all of it, unless something else is named. */
const EVERY = /翻译|译成|校对|勘误|\b(?:translate|proof-?read|copy-?edit)\b/i;
/** What is selected, or where the cursor is. */
const HERE =
  /[这那此该]\s*[一两几]?[段句节行处]|选中|\bthis (?:paragraph|sentence|section|line|part|bit|word|heading)\b|\bthese\b|\bhere\b|\bselect\w*/i;
/** What only somebody can do who has read all of it. */
const SUMS =
  /总结|概括|概述|摘要|归纳|提炼|梳理|整理成|要点|重点|对比|比较|\b(?:summar\w*|overview|abstract|introduction|conclusions?|(?:key|main) \w+|takeaways|compare|(?:re)?organi[sz]e|restructure|glossary)\b/i;
/** A question about all there is. */
const ANYWHERE =
  /有没有|有无|是否有|哪些|所有|全部|列出|风险|问题|遗漏|缺少?|矛盾|不一致|讲了|说了|主要|\b(?:any|all|every|each|list|risks?|issues|problems|gaps|missing|unclear|inconsisten\w*|contradict\w*|most important)\b|\bwhat(?:['’]s| is| does) (?:this|the) (?:document|text|report|contract|letter|paper|file)\b/i;
/** How it is written and looks, and what is wrong with that. */
const FORM =
  /格式|排版|版式|标题|编号|序号|样式|空行|空段|空格|标点|引号|错|统一|规范|整理|清理|美化|问题|一致|检查|毛病|术语|\b(?:format\w*|layout|headings?|(?:re)?number(?:s|ed|ing)?|styl\w+|spac(?:es?|ing)|blank|empty|punctuation|quot\w+|typos?|mistakes?|errors?|wrong|problems?|issues?|(?:in)?consisten\w*|clean|tidy|neat\w*|check\w*|proof\w*|fix\w*|correct\w*|professional\w*|terminology|spell\w*)\b/i;
/** Which headings there are, how they are numbered, and how all of it looks. */
const HEADINGS =
  /标题|编号|序号|层级|级别|格式|排版|版式|样式|规范|美化|\b(?:headings?|titles?|(?:re)?number(?:s|ed|ing)?|levels?|outline|structur\w*|format\w*|layout|styl\w+|professional\w*|tidy|clean)\b/i;
/** “What did Ben change?” */
const CHANGED =
  /(?:改|删|加)(?:了|过)?(?:什么|哪些?|哪里|几处)|谁(?:改|删|加)|改动|有什么变化|\b(?:what|who|which|where)\b[^?]*\b(?:chang|edit|revis|delet|add|remov)\w*|\bwhat(?:['’]s| is) (?:new|different)\b/i;
const COMMENTS = /批注|评论|\bcomments?\b/i;
/** All of it but for something. */
const EXCEPT = /除了?|以外|之外|\b(?:except|but for|all but|other than|apart from)\b/i;
const AT_TOP =
  /开头|最前|顶部|文首|前面加|\b(?:at|to|on) the (?:top|beginning|start|front|very top)\b|\b(?:open|begin|start) with\b/i;
/** What a model says about its text, in the text. */
const ABOUT_ITSELF =
  /^(?:here(?:['’]s| is)|below is|the following is|以下是|下面是)[^.。:：]{0,60}(?:revis|rewrit|updat|correct|improv|translat|version|修改|改写|润色|翻译|更正|版本)[^.。:：]{0,30}[:：]|[([（【](?:note|注|说明|revised|updated|修改后|已修改|改动)\s*[:：][^)\]）】]*[)\]）】]\s*$/i;
/** One term in the place of another, as people ask for it. */
const TERMS = [
  /[把将](?:所有|全部|全文|文中|里面|中)*(?:的)?\s*[“「"']([^”」"']+)[”」"'][^“「"'。；;]{0,12}(?:改|换|替换|统一)[^“「"'。；;]{0,6}\s*[“「"']([^”」"']+)[”」"']/,
  /\b(?:replace|change|turn|rename|swap)\b[^“"'.]{0,30}[“"']([^”"']+)[”"'][^“"'.]{0,30}\b(?:with|to|into|by|for)\b\s*[“"']([^”"']+)[”"']/i,
];

const newTexts = (changes: DocChange[]): string[] =>
  changes.flatMap((one) => {
    if (one.kind === 'words') return one.texts.map(({ now }) => now);
    if (one.kind !== 'add') return [];
    return one.made.map((made) =>
      'rows' in made
        ? made.rows.map((row) => row.join('\n')).join('\n')
        : made.parts.map(({ text }) => text).join(''),
    );
  });
/** How much of a text is still there, in new words. */
function keptIn(text: string, others: string): number {
  const words = tokenize(text).filter((token) => /[\p{L}\p{N}]/u.test(token));
  const there = new Set(tokenize(others.toLowerCase()));
  return words.length
    ? words.filter((word) => there.has(word.toLowerCase())).length / words.length
    : 1;
}
/** Shorter texts have too few words to tell anything. */
const ENOUGH = 40;
const TRANSLATES = /翻译|译[成为]|\btranslat/i;
const DATE = /\b(\d{4})[-/](\d{1,2})[-/](\d{1,2})\b|\b(\d{1,2})[./](\d{1,2})[./](\d{4}\b)?/g;
/** A text without the dates that are known in another form: 22.04.2027 for 22 April 2027. */
function withoutDates(text: string, sources: string[]): string {
  if (!/\d[./-]\d/.test(text)) return text;
  const known = new Set(sources.flatMap((source) => source.match(/\d+/g)?.map(Number) ?? []));
  return text.replace(DATE, (all, ...parts: (string | undefined)[]) => {
    const [year, month, day, first, second, last] = parts;
    const own = [year ?? last, day ?? first, day ? month : second].map((one) => Number(one ?? 0));
    // Of day and month nobody can tell which comes first.
    const isKnown = own[2] <= 12 ? known.has(own[1]) : known.has(own[2]) && own[1] <= 12;
    return isKnown && (!own[0] || known.has(own[0])) ? ' ' : all;
  });
}
const wordsIn = (text: string) =>
  tokenize(text).filter((token) => /[\p{L}\p{N}]/u.test(token)).length;
/** How much a text says, by its length: a Chinese character is worth about three letters. */
const sizeOf = (text: string) => {
  const han = text.match(/[\u3400-\u9fff]/g)?.length ?? 0;
  return text.trim().length + 2 * han;
};
/** A short line, such as a name or a heading, and a text that is much longer than that. */
const MUCH_MORE = 45;
const FIGURE = /^[\s\d.,:%‰+\-–—()/€$£¥￥]*\d[\s\d.,:%‰+\-–—()/€$£¥￥]*$/;

/** The slips that each of these words is about. Where a request has none of them, it is about all. */
const SLIPS: [RegExp, Noticed['kind'][]][] = [
  [/空行|空段|\b(?:empty|blank) (?:lines?|paragraphs?|rows?)\b/i, ['empty']],
  [/编号|序号|\b(?:re)?number(?:s|ed|ing)?\b/i, ['headings', 'levels', 'uneven', 'numbers']],
  [/标题|\bheadings?\b/i, ['headings', 'levels', 'uneven', 'numbers']],
  [/空格|\bspac(?:es?|ing)\b/i, ['spaces']],
  [/标点|\bpunctuation\b/i, ['punctuation', 'quotes', 'open']],
  [/引号|\bquot\w+/i, ['quotes', 'open']],
  [
    /错别?字|拼写|语法|语病|校对|勘误|\b(?:typos?|spell\w*|mis-?spell\w*|grammar|mistakes?|errors?|proof-?read\w*)\b/i,
    ['repeated', 'spaces', 'punctuation', 'slip', 'open', 'blank', 'spellings', 'dates', 'quotes'],
  ],
  [/术语|一致|\b(?:terminology|terms|(?:in)?consisten\w*)\b/i, ['spellings', 'dates', 'quotes']],
  [
    /格式|排版|版式|样式|美化|规范|\b(?:format\w*|layout|styl\w+|professional\w*)\b/i,
    [
      ...(['headings', 'levels', 'uneven', 'numbers', 'dashes', 'looks', 'empty'] as const),
      ...(['spaces', 'quotes', 'dates'] as const),
    ],
  ],
];
/** A text of which more goes than this is hardly there any more, and one of fewer words is short. */
const MOST_LOST = 0.7;
const FEW_WORDS = 30;

export interface WantedOptions {
  words: string;
  turns: PastTurn[];
  context: MaterialContext;
  /** The document when the request was sent, and as it is now. */
  read: DocRead;
  now?: DocRead;
  /** 2026-12-30: a letter has it. */
  today: string;
  looked?: string;
  noted?: string[];
}
export class Wanted {
  readonly question: boolean;
  /** Only mistakes are to be corrected. */
  readonly proof: boolean;
  /** Every paragraph is to be gone through, of all of it or of the part that is named. */
  readonly goesThrough: boolean;
  /** All of it has to be read before anything can be said or written. */
  readonly needsAll: boolean;
  /** The part that the request names, when that is more than a paragraph. */
  readonly scope?: Stretch;
  /** It is about form: what slips there are is of interest. */
  readonly aboutForm: boolean;
  /** The kinds of slips it is about, where it doesn't speak of all there may be. */
  readonly noticing?: Noticed['kind'][];
  /** It is about headings, their numbers and levels, among others. */
  readonly aboutHeadings: boolean;
  /** It is about tracked changes that are there: who changed what. */
  readonly aboutTracked: boolean;
  /** It is about comments that are there. */
  readonly aboutComments: boolean;
  /** It names a place other than what is selected. */
  readonly isElsewhere: boolean;
  /** What was changed last, where the request only says how that is to be. */
  readonly follows?: Stretch;
  /** What it names, or goes on with: only that is to change. */
  private readonly focus: Stretch[];
  private readonly shorter: boolean;
  /** What goes is named: some paragraphs, or all there is. */
  private readonly namesWhatGoes: boolean;
  private readonly terms: { from: string; to: string }[];

  constructor(private readonly options: WantedOptions) {
    const { words, read } = options;
    this.proof = PROOF.test(words) && !/[?？]\s*$|有没有|有无/.test(words);
    this.question = asksOfText(words) && !this.proof;
    this.aboutForm = this.proof || FORM.test(words);
    this.aboutHeadings = !this.question && HEADINGS.test(words);
    const slips = SLIPS.flatMap(([names, kinds]) => (names.test(words) ? kinds : []));
    if (slips.length) this.noticing = [...new Set(slips)];
    this.aboutTracked = TRACKED.test(words) || CHANGED.test(words);
    this.aboutComments =
      COMMENTS.test(words) && !this.question && !GONE.test(words) && read.info.comments.length > 0;
    this.shorter = SHORTER.test(words.replace(ADDS, ' '));
    // Words in quotes are looked for, and are no place.
    const before = options.turns[options.turns.length - 1]?.words;
    const all = namedIn(words.replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…'), read, before);
    const named = all.filter(({ here }) => !here);
    const places = named.flatMap(({ at }) => at);
    const parts = places.filter(({ from, to }) => to > from);
    const isWhole = WHOLE.test(words);
    if (parts.length && parts.length === places.length)
      this.scope = {
        from: Math.min(...parts.map(({ from }) => from)),
        to: Math.max(...parts.map(({ to }) => to)),
      };
    this.isElsewhere = isWhole || named.length > 0;
    const isAll = isWhole || EXCEPT.test(words) || this.question;
    if (!all.length && !isAll && goesOn(words)) this.follows = this.lastPlace();
    this.focus = isAll
      ? []
      : [...all.flatMap(({ at }) => at), ...(this.follows ? [this.follows] : [])];
    this.namesWhatGoes = GONE.test(words) && this.isElsewhere;
    this.goesThrough =
      !this.question &&
      (this.scope || (isWhole && !places.length)
        ? this.proof || THROUGH.test(words)
        : !places.length && !HERE.test(words) && (this.proof || EVERY.test(words)));
    this.needsAll =
      !this.goesThrough &&
      !places.length &&
      !HERE.test(words) &&
      (SUMS.test(words) || (this.question && (isWhole || ANYWHERE.test(words))));
    this.terms = TERMS.flatMap((ask) => {
      const [, from, to] = ask.exec(words) ?? [];
      return from && to && from !== to ? [{ from, to }] : [];
    }).slice(0, 1);
  }

  /** Where the last request changed something, if that is one place and still reads like that. */
  private lastPlace(): Stretch | undefined {
    const { turns, read } = this.options;
    const { places = [] } = turns[turns.length - 1] ?? {};
    const at = places.flatMap((place) => {
      const [, number, start, more] = /^¶(\d+) “([^]*?)(…)?”$/.exec(place) ?? [];
      const text = read.info.paragraphs[Number(number) - 1]?.text.replace(/\s+/g, ' ').trim();
      const isSame = text !== undefined && (more ? text.startsWith(start) : text === start);
      return isSame ? [Number(number)] : [];
    });
    if (!at.length || at.length < places.length) return undefined;
    const [from, to] = [Math.min(...at), Math.max(...at)];
    // An empty paragraph may be between them.
    return to - from < at.length * 1.5 ? { from, to } : undefined;
  }
  /** Changes to paragraphs that the request isn't about, and which operations make them. */
  elsewhere(changes: DocChange[]): { at: number[]; ops: number[] } {
    const { focus } = this;
    const strays = changes.flatMap((one) => {
      const isChange =
        ['remove', 'dress', 'rows', 'columns'].includes(one.kind) ||
        (one.kind === 'words' && one.what !== 'renumber');
      if (!focus.length || !isChange) return [];
      const at = one.ids.flatMap((id) => Number(/^p(\d+)$/.exec(id)?.[1] ?? 0) || []);
      const others = at.filter((own) => !focus.some((stretch) => isWithin(own, stretch)));
      return others.map((own) => ({ at: own, op: one.op }));
    });
    const unique = (numbers: number[]) => [...new Set(numbers)].sort((a, b) => a - b);
    return { at: unique(strays.map(({ at }) => at)), ops: unique(strays.map(({ op }) => op)) };
  }

  /** What is known: the document, the files and what was said. */
  private get sources(): string[] {
    const { words, turns, context, read, now, today, looked, noted = [] } = this.options;
    const { paragraphs, comments } = read.info;
    const [year, month, day] = today.split('-').map(Number);
    return [
      ...paragraphs.map(({ text }) => text),
      ...(now && now !== read ? now.info.paragraphs.map(({ text }) => text) : []),
      ...comments.map(({ text }) => text),
      ...partsOf(context.materials),
      ...turns.flatMap((turn) => [turn.words, turn.say]),
      ...[words, looked ?? '', ...noted, `${year} ${month} ${day}`],
    ];
  }

  /** Figures that were in a paragraph and are nowhere in the new text. */
  lostFigures(changes: DocChange[]): { id: string; figures: string[] }[] {
    if (this.shorter) return [];
    const { words } = this.options;
    const keysIn = (text: string) => extractFigures(text).map(({ key }) => key);
    const all = keysIn(newTexts(changes).join('\n'));
    // One that the request speaks of is to change.
    const asked = keysIn(words);
    const replaced = new Set(changes.flatMap(({ kind, op }) => (kind === 'add' ? [op] : [])));
    return changes.flatMap((one) => {
      // Other text comes in its place.
      if (one.kind === 'remove' && replaced.has(one.op))
        return one.texts.flatMap((text, i) => {
          const lost = extractFigures(text).filter(
            ({ key }) => !all.includes(key) && !asked.includes(key),
          );
          return lost.length ? [{ id: one.ids[i], figures: lost.map(({ shown }) => shown) }] : [];
        });
      if (one.kind !== 'words' || !['edit', 'rewrite', 'cells'].includes(one.what)) return [];
      return one.texts.flatMap(({ id, was, now }) => {
        const lost = extractFigures(was).filter(
          ({ key }) => !all.includes(key) && !asked.includes(key),
        );
        // “Make it 21 days”: 21 takes the place of what was there.
        const before = keysIn(was);
        const given = keysIn(now).filter((key) => asked.includes(key) && !before.includes(key));
        return lost.length > given.length ? [{ id, figures: lost.map(({ shown }) => shown) }] : [];
      });
    });
  }
  /** Figures of new text that are nowhere else. */
  fromNowhere(changes: DocChange[]): string[] {
    const { sources } = this;
    // The 15th is a figure as well.
    const plain = (text: string) => text.replace(/\b(\d{1,2})(?:st|nd|rd|th)\b/g, '$1');
    const all = newTexts(changes).flatMap((text) =>
      unknownFigures(withoutDates(plain(text), sources), sources),
    );
    return [...new Set(all)];
  }
  /** Figures of an answer that are nowhere else. */
  unfounded(say: string): string[] {
    const { sources } = this;
    // ¶12 is no figure, nor are the others in ¶12–15 and ¶3, 7 and 9.
    const others = '(?:\\s*(?:[-–—~～,，、和]|to|and|至|到)\\s*¶?\\s*\\d+(?![\\d.,]*[\\d%]))*';
    const plain = say.replace(new RegExp(`¶\\s*\\d+${others}`, 'g'), '');
    return unknownFigures(withoutDates(plain, sources), sources, 'talk');
  }

  /**
   * Paragraphs that are to be in another language, and that no change is about. One of a few words
   * is a name or an address, and reads the same everywhere.
   */
  untranslated(changes: DocChange[], before: Paragraph[], within?: Stretch): number[] {
    const { words } = this.options;
    if (!this.goesThrough || !TRANSLATES.test(words) || !newTexts(changes).length) return [];
    const { scope } = this;
    const touched = new Set(changes.flatMap(({ ids }) => ids));
    const isNow = hanShare(newTexts(changes).join('\n')) > 0.3;
    return before.flatMap(({ text, key, cell }, i) => {
      const at = i + 1;
      if (touched.has(`p${at}`) || key === 'contents' || cell) return [];
      if ((scope && !isWithin(at, scope)) || (within && !isWithin(at, within))) return [];
      const isChinese = hanShare(text) > 0.3;
      // It is in that language already, as far as its letters tell.
      if (isNow && isChinese) return [];
      return wordsIn(text) > (isChinese ? 8 : 4) ? [at] : [];
    });
  }

  /** How much of the document would be gone. What takes the place of something counts. */
  private lostShare(changes: DocChange[]): number {
    const all = this.options.read.info.paragraphs.reduce((sum, { text }) => sum + wordsIn(text), 0);
    const lost = changes.reduce((sum, one) => {
      if (one.kind === 'remove') return sum + wordsIn(one.texts.join('\n'));
      if (one.kind === 'add') return sum - wordsIn(newTexts([one]).join('\n'));
      if (one.kind !== 'words') return sum;
      return one.texts.reduce((own, { was, now }) => own + wordsIn(was) - wordsIn(now), sum);
    }, 0);
    return all < FEW_WORDS ? 0 : lost / all;
  }
  /**
   * Texts that are for other paragraphs than those they would take the place of: a name that becomes
   * a long text, a figure that becomes words. A model that miscounts writes all of them one too far.
   */
  misfits(changes: DocChange[]): { id: string; was: string; now: string; op: number }[] {
    if (GONE.test(this.options.words)) return [];
    return changes.flatMap((one) => {
      if (one.kind !== 'words' || !['edit', 'rewrite', 'cells'].includes(one.what)) return [];
      return one.texts.flatMap(({ id, was, now }) => {
        const isShort = was.trim().length > 0 && sizeOf(was) < ENOUGH;
        const isLonger = isShort && sizeOf(now) > sizeOf(was) + MUCH_MORE && keptIn(was, now) < 0.3;
        const isFigure = FIGURE.test(was) && !/\d/.test(now) && wordsIn(now) > 3;
        return isLonger || isFigure ? [{ id, was: was.trim(), now: now.trim(), op: one.op }] : [];
      });
    });
  }
  /** The new text right where something was taken out. */
  private inPlaceOf(ids: string[], { ids: now, after }: Pick<Resolved, 'ids' | 'after'>): string {
    let above = Math.min(...ids.map((id) => Number(id.slice(1)) || 1)) - 1;
    while (above > 0 && !now.includes(`p${above}`)) above--;
    const texts: string[] = [];
    for (let i = above ? now.indexOf(`p${above}`) + 1 : 0; now[i]?.startsWith('n'); i++)
      texts.push(after.paragraphs[i].text);
    return texts.join('\n');
  }
  /**
   * Changes that take away what nobody wants out: whole paragraphs, or most of one. Where something
   * is to go, or to be shorter, that is as much as nearly all of it.
   */
  unasked(changes: DocChange[], now?: Pick<Resolved, 'ids' | 'after'>): DocChange[] {
    const { words } = this.options;
    const wrong = new Set(this.misfits(changes).map(({ op }) => op));
    const strange = changes.filter(({ op, kind }) => kind === 'words' && wrong.has(op));
    if (GONE.test(words) || this.shorter)
      return !this.namesWhatGoes && this.lostShare(changes) > MOST_LOST
        ? changes.filter(({ kind }) => kind === 'remove' || kind === 'words')
        : strange;
    const others = newTexts(changes).join('\n');
    return changes.filter((one) => {
      if (strange.includes(one)) return true;
      if (one.kind === 'remove') {
        const text = one.texts.join('\n');
        if (one.empty || !text.trim()) return Boolean(one.table);
        const instead = now ? this.inPlaceOf(one.ids, now) : '';
        if (sizeOf(instead) < sizeOf(text) / 2) return keptIn(text, others) < 0.5;
        // It says the same in another form, or was written anew. When it is a part of the old one
        // word for word, as after a split, the rest has to be there as well.
        return keptIn(instead, text) > 0.9 && keptIn(text, instead) < 0.8;
      }
      // Where they can't be answered, one that is dealt with is taken out.
      if (one.kind === 'uncomment')
        return !(this.options.read.info.plainComments && this.aboutComments);
      if (one.kind === 'rows' && one.removed.length) return true;
      if (one.kind === 'columns' && one.removed !== undefined) return true;
      return (
        one.kind === 'words' &&
        ['edit', 'rewrite'].includes(one.what) &&
        one.texts.some(
          ({ was, now: text }) =>
            sizeOf(was) >= ENOUGH && sizeOf(text) < sizeOf(was) / 2 && keptIn(was, others) < 0.5,
        )
      );
    });
  }

  /** The language that new text should have and doesn't. */
  inAnotherLanguage(changes: DocChange[]): string[] {
    const { words, read } = this.options;
    if (namesLanguage(words) || /翻译|\btranslat/i.test(words)) return [];
    const document = read.info.paragraphs.map(({ text }) => text).join('\n');
    const isChinese = (text: string) => hanShare(text) > 0.3;
    const differs = (was: string, now: string) =>
      was.length >= 12 &&
      now.length >= 12 &&
      isChinese(was) !== isChinese(now) &&
      Math.abs(hanShare(was) - hanShare(now)) > 0.4;
    const wrong = changes.some((one) =>
      one.kind === 'words'
        ? one.texts.some(({ was, now }) => differs(was, now))
        : one.kind === 'add' && differs(document, newTexts([one]).join('\n')),
    );
    return wrong ? [isChinese(document) ? 'Chinese' : 'English'] : [];
  }

  /** Paragraphs that were only to be corrected and are written anew. */
  tooMuch(changes: DocChange[]): string[] {
    if (!this.proof) return [];
    return changes.flatMap((one) => {
      if (one.kind !== 'words' || !['edit', 'rewrite'].includes(one.what)) return [];
      return one.texts.flatMap(({ id, was, now }) => {
        const changed = editsBetween(was, now, { fine: true }).reduce(
          (sum, { from, to }) => sum + to - from,
          0,
        );
        return was.length >= ENOUGH && changed > was.length * 0.5 ? [id] : [];
      });
    });
  }

  /**
   * Longer words that a term is a part of, and that would change with it: 客户端 is no 客户. Other
   * languages have blanks between their words.
   */
  compounds(changes: DocChange[]): { term: string; words: string[]; at: number[] } | undefined {
    for (const one of changes) {
      if (one.kind !== 'words' || !one.term) continue;
      const { from } = one.term;
      if (!/^[\u4e00-\u9fff]{2,}$/.test(from)) continue;
      const longer = new RegExp(`${from}[端器]`, 'g');
      const words = new Set<string>();
      const at: number[] = [];
      for (const { id, was, now } of one.texts)
        for (const [word] of was.matchAll(longer))
          if (!now.includes(word)) {
            words.add(word);
            at.push(Number(id.slice(1)));
          }
      if (words.size) return { term: from, words: [...words], at: [...new Set(at)] };
    }
    return undefined;
  }
  /** A term that is to go everywhere, and where it still is. */
  termsLeft(paragraphs: Paragraph[]): { from: string; to: string; at: number[] }[] {
    return this.terms.flatMap(({ from, to }) => {
      const at = paragraphs.flatMap(({ text, key }, i) => {
        if (key === 'contents') return [];
        // Longer words that hold it may stay: 客户端.
        const isPart = /[\u4e00-\u9fff]/.test(from) ? new RegExp(`${from}[端群]`, 'g') : undefined;
        const own = isPart ? text.replace(isPart, '') : text;
        return termIn(own, { find: from }) ? [i + 1] : [];
      });
      return at.length ? [{ from, to, at }] : [];
    });
  }

  /**
   * What is to be moved before or behind something and isn't there after the changes, for the model:
   * it may take the one for the other.
   */
  notBeside({
    before,
    after: _,
    ids,
  }: Pick<Resolved, 'before' | 'after' | 'ids'>): string | undefined {
    const wanted = movesBeside(this.options.words);
    if (!wanted) return undefined;
    const { paragraphs } = before.info;
    const place = (words: string) => namedIn(words, before)[0]?.at[0];
    const [own, beside] = [place(wanted.what), place(wanted.to)];
    if (!own || !beside || own.from === beside.from) return undefined;
    const now = (at: number) => ids.indexOf(`p${at}`);
    const [first, target] = [now(own.from), now(beside.from)];
    if (target < 0) return undefined;
    const title = ({ from }: Stretch) => {
      const text = paragraphs[from - 1].text.trim();
      return `“${text.length > 40 ? `${text.slice(0, 40)}…` : text}”`;
    };
    const isSection = levelsOf(paragraphs)[own.from - 1] > 0;
    const p = own.from === own.to ? own.from : `"${own.from}-${own.to}"`;
    const what = isSection ? `"section":${own.from}` : `"p":${p}`;
    const to = wanted.before ? `"before":${beside.from}` : `"after":${beside.to}`;
    if (first < 0)
      return `${title(own)} is to be moved as it is, not deleted and written anew: {"op":"move",${what},${to}} does that.`;
    if (wanted.before)
      return first < target
        ? undefined
        : `${title(own)} is still behind ${title(beside)}, and is to come before it: {"op":"move",${what},${to}} does that.`;
    const last = Math.max(
      ...Array.from({ length: beside.to - beside.from + 1 }, (_, i) => now(beside.from + i)),
    );
    return first === last + 1
      ? undefined
      : `${title(own)} isn’t right behind ${title(beside)}: {"op":"move",${what},${to}} puts it there.`;
  }

  /** New text that is to be at the top and isn't. */
  isMisplaced(changes: DocChange[], ids: string[], paragraphs: Paragraph[]): boolean {
    if (!AT_TOP.test(this.options.words)) return false;
    const added = changes.flatMap((one) => (one.kind === 'add' ? [ids.indexOf(one.ids[0])] : []));
    if (!added.length) return false;
    const isText = ({ text, key }: Paragraph) =>
      Boolean(text.trim()) && key !== 'title' && key !== 'subtitle' && key !== 'contents';
    // Before the first paragraph that was there, but for the title and what is with it.
    const first = paragraphs.findIndex((one, i) => isText(one) && !ids[i].startsWith('n'));
    return first >= 0 && Math.min(...added) > first + 1;
  }

  /** New text that speaks of itself: “Here is the revised paragraph”. */
  aboutItself(changes: DocChange[]): string[] {
    const { paragraphs } = this.options.read.info;
    const known = paragraphs.map(({ text }) => text).join('\n');
    return newTexts(changes).flatMap((text) => {
      const [own] = ABOUT_ITSELF.exec(text.trim()) ?? [];
      return own && !known.includes(own) ? [own] : [];
    });
  }
}
