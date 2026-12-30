// What a request wants, and how the changes of an answer stand to it.
import { editsBetween } from '../../document/edits';
import { termIn } from '../../document/terms';
import { hanShare } from '../../document/tidy';
import type { Paragraph } from '../../document/types';
import { tokenize } from '../../core/markup';
import { extractFigures } from '../../core/figures';
import { asksOfText, namesLanguage } from '../../core/intent';
import type { MaterialContext } from '../../presentation/types';
import type { PastTurn } from '../shared/conversation';
import { partsOf, unknownFigures } from '../shared/figures';
import type { DocChange } from './desk';
import { namedIn } from './map';
import type { DocRead, Stretch } from './read';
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
/** “What did Ben change?” */
const CHANGED =
  /(?:改|删|加)(?:了|过)?(?:什么|哪些?|哪里|几处)|谁(?:改|删|加)|改动|有什么变化|\b(?:what|who|which|where)\b[^?]*\b(?:chang|edit|revis|delet|add|remov)\w*|\bwhat(?:['’]s| is) (?:new|different)\b/i;
const COMMENTS = /批注|评论|\bcomments?\b/i;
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
  /** It is about tracked changes that are there: who changed what. */
  readonly aboutTracked: boolean;
  /** It is about comments that are there. */
  readonly aboutComments: boolean;
  /** It names a place other than what is selected. */
  readonly isElsewhere: boolean;
  private readonly shorter: boolean;
  /** What goes is named: some paragraphs, or all there is. */
  private readonly namesWhatGoes: boolean;
  private readonly terms: { from: string; to: string }[];

  constructor(private readonly options: WantedOptions) {
    const { words, read } = options;
    this.proof = PROOF.test(words) && !/[?？]\s*$|有没有|有无/.test(words);
    this.question = asksOfText(words) && !this.proof;
    this.aboutForm = this.proof || FORM.test(words);
    this.aboutTracked = TRACKED.test(words) || CHANGED.test(words);
    this.aboutComments =
      COMMENTS.test(words) && !this.question && !GONE.test(words) && read.info.comments.length > 0;
    this.shorter = SHORTER.test(words.replace(ADDS, ' '));
    // Words in quotes are looked for, and are no place.
    const named = namedIn(words.replace(/“[^”]*”|"[^"]*"|「[^」]*」/g, '…'), read).filter(
      ({ here }) => !here,
    );
    const places = named.flatMap(({ at }) => at);
    const parts = places.filter(({ from, to }) => to > from);
    const isWhole = WHOLE.test(words);
    if (parts.length && parts.length === places.length)
      this.scope = {
        from: Math.min(...parts.map(({ from }) => from)),
        to: Math.max(...parts.map(({ to }) => to)),
      };
    this.isElsewhere = isWhole || named.length > 0;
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
    // ¶12 is no figure.
    return unknownFigures(withoutDates(say.replace(/¶\s*\d+/g, ''), sources), sources, 'talk');
  }

  /**
   * Paragraphs that are to be in another language, and that no change is about. One of a few words
   * is a name or an address, and reads the same everywhere.
   */
  untranslated(changes: DocChange[], before: Paragraph[]): number[] {
    const { words } = this.options;
    if (!this.goesThrough || !TRANSLATES.test(words) || !newTexts(changes).length) return [];
    const { scope } = this;
    const touched = new Set(changes.flatMap(({ ids }) => ids));
    const isNow = hanShare(newTexts(changes).join('\n')) > 0.3;
    return before.flatMap(({ text, key, cell }, i) => {
      const at = i + 1;
      if (touched.has(`p${at}`) || key === 'contents' || cell) return [];
      if (scope && (at < scope.from || at > scope.to)) return [];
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
   * Changes that take away what nobody wants out: whole paragraphs, or most of one. Where something
   * is to go, or to be shorter, that is as much as nearly all of it.
   */
  unasked(changes: DocChange[]): DocChange[] {
    const { words } = this.options;
    if (GONE.test(words) || this.shorter)
      return !this.namesWhatGoes && this.lostShare(changes) > MOST_LOST
        ? changes.filter(({ kind }) => kind === 'remove' || kind === 'words')
        : [];
    const others = newTexts(changes).join('\n');
    return changes.filter((one) => {
      if (one.kind === 'remove') {
        const text = one.texts.join('\n');
        if (one.empty || !text.trim()) return Boolean(one.table);
        // It says the same in another form.
        return keptIn(text, others) < 0.5;
      }
      if (one.kind === 'uncomment') return true;
      if (one.kind === 'rows' && one.removed.length) return true;
      if (one.kind === 'columns' && one.removed !== undefined) return true;
      return (
        one.kind === 'words' &&
        ['edit', 'rewrite'].includes(one.what) &&
        one.texts.some(
          ({ was, now }) =>
            was.length >= ENOUGH && now.length < was.length / 2 && keptIn(was, others) < 0.5,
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
