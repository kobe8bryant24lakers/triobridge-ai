import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import {
  asksForDeck,
  asksForDirection,
  asksForLooks,
  asksForTitle,
  asksForWholeSlide,
  asksNothing,
  asksOnly,
  asksToDropSlides,
  asksToSwap,
  movesBeside,
  namesLanguage,
  slideScope,
  slidesAlone,
  slidesNamed,
  slidesTitled,
  slidesWanted,
  speaksOfNumbers,
  translationInto,
  undoAsked,
  undoesMore,
} from '../../core/intent';
import { extractFigures } from '../../core/figures';
import { ModelError } from '../../core/model-client';
import type { ChatMessage, CompletionPurpose } from '../../core/types';
import { askedOf, shapeOf } from '../../presentation/apply-check';
import type {
  Material,
  MaterialContext,
  PresentationAccess,
  PresentationSnapshot,
  ShapePatch,
} from '../../presentation/types';
import { readAnswer, type Answer } from './answer';
import type { Applied, DeckEditor } from './apply';
import { asMaterial, buildDeck, isBlank, taskOf } from './builder';
import {
  dataOf,
  resolveChanges,
  slidesNeeded,
  statementsOf,
  wordsOf,
  type DeckAbilities,
  type DeckChange,
  type Only,
  type Resolved,
} from './changes';
import { completeSlides, deckListing, readDeck, type DeckRead } from './map';
import {
  correction,
  deckMessages,
  misread,
  TOO_LONG,
  type PastTurn,
  type Progress,
} from './prompt';
import { isNumbering, numberOf, pageNumbers, repeatedKeys } from './repeated';
import { fieldsOf } from './settle';
import {
  afterChanges,
  isForeign,
  lostFigures,
  partsOf,
  patchesOf,
  reviewDeck,
  slideText,
  tableParts,
  tellIssue,
  unheardOf,
  unknownFigures,
  type Issue,
} from './review';

/** How often the model is asked for one request at most. */
const MOST_ROUNDS = 12;
/** How often an answer goes back to be corrected before what can be made of it is made. */
const MOST_CORRECTIONS = 2;
/** How often the result is put right after a look at it. */
const MOST_REPAIRS = 2;
/** How often the model may promise more without a change. */
const MOST_PROMISES = 2;

/** Changes the person decides on, in Ask first. */
export interface Proposal {
  changes: DeckChange[];
  before: PresentationSnapshot;
  /** Those that aren't ticked, by ID. */
  left?: string[];
}
/** Changes that were made in one go. */
export interface Round {
  changes: DeckChange[];
  before: PresentationSnapshot;
  applied: Applied;
}
/**
 * Why an answer goes back: something can't be done, it goes beyond the selected objects, something
 * wouldn't fit, figures would get lost, others have no source, there are no changes, slides would
 * go that nobody asked to delete, it makes another deck instead of changing this one, it leaves
 * slides apart that were to be one, it adds a slide instead of changing one, there would be
 * another number of slides than was asked for, it changes backgrounds that nobody asked about, it
 * makes up what somebody said, it may change another slide than is meant, it makes other figures
 * of those there are, or it isn't about the page numbers, as the request is.
 */
export type Why =
  | 'cannot'
  | 'beyond'
  | 'looks'
  | 'lost'
  | 'unknown'
  | 'empty'
  | 'fewer'
  | 'apart'
  | 'together'
  | 'beside'
  | 'number'
  | 'background'
  | 'quote'
  | 'other'
  | 'figures'
  | 'numbers';
/** What is wrong with an answer, in the model's terms. */
interface Problem {
  why: Why;
  text: string;
  /** The figures it is about, for the person. */
  figures?: string[];
  /** It is only asked about once, however often the answer went back before. */
  once?: boolean;
  /** The object that wouldn't look right, as slide/object. */
  about?: string;
}
/** A step of the thought process: what was read, thought, checked and made. */
export type Step =
  | { kind: 'read'; slides: number; selected: number[]; objects: number }
  /** What the model says of how it decides, and how long it took. */
  | { kind: 'thought'; text: string; seconds: number }
  /** Its changes went back to it, and why. */
  | { kind: 'returned'; why: Why[]; figures?: string[] }
  /** Its answer couldn't be read. */
  | { kind: 'misread' }
  /** Changes were made, and so many things don't look right after them. */
  | { kind: 'made'; changes: number; issues: number }
  /** What earlier requests changed was taken back. */
  | { kind: 'undone'; requests: number }
  /** A deck of its own was planned and written. */
  | { kind: 'deck'; slides: number; seconds: number };
export interface TurnState {
  phase:
    'reading' | 'thinking' | 'planning' | 'building' | 'changing' | 'checking' | 'waiting' | 'done';
  /** While changing: the slide being made, moved or taken out. */
  change?: DeckChange;
  /** What was read: how many slides, and the numbers of the selected ones. */
  deck?: { slides: number; selected: number[]; objects: number };
  steps: Step[];
  /** The model's words: the latest, and those of the parts before it. */
  say: string;
  earlier: string[];
  rounds: Round[];
  proposal?: Proposal;
  /** The request is a question: what the model would change is only proposed, in Auto-edit too. */
  question?: boolean;
  /** So are changes that leave less than half of the slides, though nobody asked for fewer. */
  fewer?: { from: number; to: number };
  /** Or that delete these slides, by number, though nobody asked for it. */
  gone?: number[];
  /** Or that don't keep to the request, after the model was told: which slides, and how many. */
  doubt?: Why;
  /** And, in Auto-edit, a chart or a table with these figures, which are from nowhere. */
  unsure?: string[];
  /** In Ask first: a deck of its own, whose plan the person sees in the deck builder. */
  builder?: { pages: number; brief: string };
  /** What still doesn't look right after the changes. */
  issues: { person: () => string }[];
  /** Changes the model asked for that weren't made, in words. */
  omitted: (() => string)[];
  /** The person turned the changes down. */
  discarded?: boolean;
  /** The turn's changes were taken back, but for some values changed since. */
  undone?: { left: number };
}
export interface TurnOptions {
  words: string;
  /** Changes are made without asking. */
  automatic: boolean;
  turns: PastTurn[];
  /** The same turns, to take back what they changed. */
  earlier?: DeckTurn[];
  access: PresentationAccess;
  editor: DeckEditor;
  context: MaterialContext;
  request: (
    messages: ChatMessage[],
    signal: AbortSignal,
    purpose?: CompletionPurpose,
  ) => Promise<string>;
  onChange: (state: TurnState) => void;
}
/** An answer, what is to be done after it, and what is wrong with that. */
interface Attempt {
  answer: Answer;
  resolved: Resolved;
  problems: Problem[];
}
type Alone = 'numbers' | 'new' | 'gone';
/** Whether an answer is worse than another: more of it can't be made, or nothing is left of it. */
function worse(one: Attempt, other: Attempt): boolean {
  // Not to do it at all is better than what nobody asked for.
  if (other.problems.some(({ why }) => why === 'background' || why === 'quote')) return false;
  const refused = ({ resolved }: Attempt) => resolved.refused.length + resolved.beyond.length;
  if (refused(one) !== refused(other)) return refused(one) > refused(other);
  if (!one.resolved.changes.length && other.resolved.changes.length) return true;
  return one.problems.length > other.problems.length;
}
/** What is wrong with a part of an answer only: the rest of it is right as it is. */
const PARTIAL: Why[] = ['cannot', 'looks', 'beyond'];
/**
 * An answer with what was right in the one before, which had to be corrected in a part. A model
 * often gives that part only, though it is asked for all.
 */
function completed(next: Resolved, before?: Attempt): Resolved {
  if (!before || !next.changes.length) return next;
  const { problems, resolved } = before;
  if (problems.some(({ why }) => !PARTIAL.includes(why))) return next;
  const wrong = problems.flatMap(({ about }) => about ?? []);
  /** Whether the new answer is about the same: the slide, the object, or slides to add or move. */
  const again = (one: DeckChange) =>
    next.changes.some((other) => {
      const same = slidesOf(other).some((id) => slidesOf(one).includes(id));
      if (one.kind === 'edit')
        return other.kind === 'edit' ? objectOf(other.patch) === objectOf(one.patch) : same;
      if (one.kind === 'background') return same && other.kind !== 'edit';
      if (one.kind === 'rebuild') return same;
      return other.kind === one.kind;
    });
  const kept = resolved.changes.filter(
    (one) =>
      !again(one) &&
      !wrong.some(
        (about) =>
          patchesOf(one).some((patch) => about === objectOf(patch)) ||
          about.startsWith(`${one.id}/`),
      ),
  );
  if (!kept.length) return next;
  return {
    ...next,
    // The numbers of the two answers may be the same.
    changes: [...next.changes, ...kept.map((one) => ({ ...one, id: `b${one.id}` }))],
    saved: next.saved + (kept.some(({ kind }) => kind === 'rebuild') ? resolved.saved : 0),
  };
}
/** Words that ask for something made of what is there. */
const FROM_HERE =
  /根据|基于|依据|按照|总结|概括|摘要|[一这]份内容|版本|员工版|客户版|\b(?:based on|from (?:this|the|these)|version|summar\w*|recap)\b/i;
/** Words that say something was done. */
const DONE =
  /已(?:经|把|将|为|在|按|根据|对|全部|统一)?[^，。]{0,30}(?:改|换|加|增|删|移|做|调|统一|翻译|重|更新|设|拆|合并)|(?:改|加|做|换|调|删|移)(?:好|完|掉)了|我把|\bI(?:’ve|'ve| have)?(?: now| just)? (?:added|changed|moved|deleted|removed|rebuilt|made|updated|replaced|renamed|shortened|tightened|translated|applied|set|turned|redesigned|rewrote|rewritten|enlarged|aligned|split|merged)\b|\b(?:is|are|has|have|shows?) now\b|\bnow (?:has|have|is|are|shows?|makes?)\b/i;
/** Words that ask the person for something. */
const ASKS =
  /[?？]\s*$|请(?:先)?(?:提供|告诉|说明|给出|补充|确认)|\bplease (?:provide|tell|share|give|send|let me know|confirm)\b/i;
/** Thoughts about an answer that went back, not about the deck. */
const ABOUT_FORM =
  /\b(?:previous|last|earlier|first) (?:attempt|answer|reply|response|try)\b|\bJSON\b|['"‘“`](?:set|style|replace|rebuild|add|duplicate|delete|move|background|deck|undo|op)['"’”`]|\b(?:set|style|replace|rebuild|duplicate) operation|\b(?:fixed|corrected) the (?:error|approach|answer|operation)|(?:set|style|replace|rebuild|duplicate|op) ?(?:操作|指令)|字段|上一?[轮次]的?(?:尝试|回[复答])?|之前的(?:尝试|回[复答])|刚才的尝试|无法应用/i;
const claims = (answer: Answer) => !asksForChanges(answer) && DONE.test(answer.say);
/** Words that ask for something to go, or for fewer slides. */
const GONE =
  /删|去掉|去除|移除|拿掉|撤掉|不要|不需要|清除|清理|剔除|多余|重复|替换|代替|换掉|\b(?:delete|remove|drop|discard|get rid|leave out|cut|without|redundant|unnecessary|replace|instead)|\btake\b.{0,30}\b(?:out|away|off)\b/i;
const FEWER =
  /精简|压缩|合并|并[到入]|浓缩|缩短|缩减|减[到少至]|控制在|不超过|只留|只保留|简短|[成到为只剩共用][^，。]{0,3}[一二两三四五1-5]\s*页|condense|shorten|shorter|merge|combine|fewer|reduce|at most|no more than|\bcut\b.{0,20}\b(?:down|to)\b|summar|\b(?:to|into|in|on|only|just) (?:a single|one|two|three|four|five|[1-5]) slides?\b/i;

/** Words that name slides to say something of the others. */
const OTHERS =
  /只|其[余他它]|除|以外|剩|[之以][前后]|[前后]面|到最后|\b(?:only|just|all but|except|others?|rest|everything|after|before|behind|following|keep)\b/i;
/** Words that name a slide the others are to be like, or say where something is from. */
const ALIKE =
  /像|照|参考|根据|依据|一样|同样|一致|相同|其他|\b(?:like|same|match\w*|based on|from|according to|others?|consistent)\b/i;
/** Words that leave some slides out: 封面不要页码. */
const SOME =
  /封面|首页|[末尾]页|目录|只|除|以外|其[余他它]|这[一两几]?[页张]|\b(?:cover|title|first|last|agenda|only|except|but|this|these)\b/i;
/** Words that say more than one thing. */
const SEVERAL = /[，,;；。]\s*\S|\band\b|并且|并把|再|然后|同时/i;
/** Words that want slides to become one. */
const TOGETHER =
  /(?:合并|合成|合到|并到|并成|并入|放[在到进])[^，。]{0,6}(?:一页|一张)|合并[^，。]{0,4}[第这][^，。]{0,16}页|\b(?:merge|combine|join)\b[^.]{0,30}\bslides?\b|\b(?:put|bring|fit)\b[^.]{0,40}\b(?:on|onto|into|in) (?:one|a single|the same) slide\b/i;

/** Words that are about how slides look, or want them better in any way. */
const LOOK =
  /背景|底[色图]|色|风格|样式|主题|设计|美化|好看|漂亮|高级|专业|优化|改进|提升|完善|统一|单调|[红橙黄绿青蓝紫黑白灰]|\b(?:back(?:ground|drop)s?|dark|light|colou?r\w*|looks?|styl\w+|theme|\w*design\w*|beautif\w*|nicer|better|polish\w*|professional\w*|improve\w*|modern|elegant|visual\w*|red|orange|yellow|green|blue|purple|black|white|gr[ae]y)\b/i;
/** Words that ask for what somebody said, and words that only keep its place. */
const QUOTE = /引用|语录|名言|原话|寄语|证言|\bquot(?:es?|ations?)\b|\btestimonials?\b/i;
const OPEN = /待补|待定|待填|此处|to be (?:added|confirmed)|\bTBD\b|placeholder|\[[^\]]*\]/i;
/** Words that ask for a new slide, or say where it goes. */
const NEW_SLIDE =
  /(?:加|增|插入?|补|做|写|来|放)[^，。]{0,6}[一二两三四五\d]\s*[页张]|新的?一?[页张]|[后前]面|之[后前]|\b(?:add|insert|make|create|write)\s+(?:me\s+)?(?:an?|one|another|two|three|some|\d)\b(?:\s+(?!(?:to|on|of|in|into|from|at|the|this)\b)[\w-]+){0,4}\s+slides?\b(?!\s*\d)|\bnew\b[^.]{0,20}\bslides?\b|\b(?:after|before|behind)\b/i;

/** Words that ask for figures in another form, which makes others of them. */
const CONVERTS =
  /四舍五入|取整|整数|约数|小数|换算|折合|折成|单位|百分|增[长幅]|\b(?:round\w*|convert\w*|currenc\w*|units?|decimals?|percent\w*|estimate\w*|approximate\w*|growth)\b/i;
/** Words that make two slides of one, or say that one holds too much. */
const SPLIT =
  /拆|分[成为开]|[两二三几多]\s*[页张]|太[满挤多密长]|挤|密|\b(?:split|divide|break|separate|two|three|several|crowded|full|busy|dense|too much|too long)\b/i;
const COPY =
  /复制|拷贝|副本|版本|\b(?:cop(?:y|ies)|duplicate|clone|versions?|variants?|variations?)\b/i;

/** Slides that are named, which is no amount: 第 1 页, 第 2 到 5 页. */
const NAMED =
  /第\s*[\d一二两三四五六七八九十]+(?:\s*页?\s*[、，,和与及到至–—~～-]\s*第?\s*[\d一二两三四五六七八九十]+)*\s*页/g;
/** A request that agrees to what was said before it. */
const YES =
  /^\s*(?:是的?|对|好的?|行|可以|没问题|同意|按你说的|就这样|照做|yes|yep|sure|ok(?:ay)?|please do|go ahead|do (?:it|that)|sounds good)(?![\w])/i;

/** The slides that words name, by number or by title. */
const namedIn = (words: string, { slides }: PresentationSnapshot): number[] => [
  ...new Set([
    ...slidesNamed(words, slides.length),
    ...slidesTitled(
      words,
      slides.map(({ title }) => title),
    ),
  ]),
];
/** The slide that words move, and the one it is to go beside: “the risks before the stores”. */
function besideIn(words: string, deck: PresentationSnapshot) {
  const found = movesBeside(words);
  const [slide, to] = [found?.what ?? '', found?.to ?? ''].map((part) => {
    const named = [part, `the ${part.replace(/^the\s+/i, '')} slide`, `${part}那页`].map((one) =>
      namedIn(one, deck),
    );
    return named.find((some) => some.length === 1)?.[0];
  });
  return found && slide && to && slide !== to ? { slide, to, before: found.before } : undefined;
}
/** What a request may change when objects are selected, unless its words name more. */
function selectionFor(read: DeckRead, words: string): Only | undefined {
  const { selectedSlides, selectedObjects, snapshot } = read;
  if (!selectedObjects.length || asksForWholeSlide(words) || slideScope(words) === 'all')
    return undefined;
  if (namedIn(words, snapshot).length) return undefined;
  return { slideId: selectedSlides[0], shapeIds: selectedObjects };
}

/** As much of a text as goes along to say what it was, and of what was proposed. */
const MOST_WAS = 200;
const MOST_OFFERED = 6000;
/** A change in a few words for the model, which reads them in later requests. */
function noted(change: DeckChange, snapshot: PresentationSnapshot): string {
  const { slides } = snapshot;
  const at = (id: string) => slides.findIndex((slide) => slide.id === id) + 1;
  const list = (ids: string[]) => `slide ${ids.map(at).join(', ')}`;
  const made = (titles: { title: string }[]) => titles.map(({ title }) => `“${title}”`).join(', ');
  const keysOf = (patch: ShapePatch) =>
    askedOf(patch)
      .map(([key]) => key)
      .join(', ');
  switch (change.kind) {
    case 'edit': {
      const { slideId, shapeId, text } = change.patch;
      const was = shapeOf(snapshot, change.patch)?.text?.replace(/\s+/g, ' ').trim();
      const old = text !== undefined && was ? ` (was “${was.slice(0, MOST_WAS)}”)` : '';
      return `slide ${at(slideId)} #${shapeId}: ${keysOf(change.patch)}${old}`;
    }
    case 'background':
      return `slide ${at(change.slideId)}: background`;
    case 'rebuild':
      return `${list(change.slideIds)} (${made(slides.filter(({ id }) => change.slideIds.includes(id)))}) made again as ${made(change.made.slides)}`;
    case 'add':
      return `added ${made(change.made.slides)} ${change.afterId ? `after slide ${at(change.afterId)}` : 'at the front'}`;
    case 'copy': {
      const set = patchesOf(change).map((patch) => `#${patch.shapeId}: ${keysOf(patch)}`);
      return `copied slide ${at(change.slideId)} ${change.afterId ? `after slide ${at(change.afterId)}` : 'to the front'}${set.length ? `, and changed on the copy ${set.join(', ')}` : ''}`;
    }
    case 'text':
      return `put “${change.text.slice(0, MOST_WAS)}” on ${list(change.boxes.map(({ slideId }) => slideId))}`;
    case 'erase':
      return `took ${change.shapeIds.map((id) => `#${id}`).join(', ')} off slide ${at(change.slideId)}`;
    case 'undo':
      return `took back what the ${change.requests > 1 ? `${change.requests} requests` : 'request'} before changed`;
    case 'delete':
      return `deleted ${list(change.slideIds)}`;
    case 'move':
      return `moved ${list(change.slideIds)} ${change.afterId ? `after slide ${at(change.afterId)}` : 'to the front'}`;
  }
}

/**
 * One request of the conversation, from reading the deck to a look at the result. It asks the
 * model as often as the task needs, and shows what it does through `onChange`.
 */
export class DeckTurn {
  state: TurnState = {
    phase: 'reading',
    steps: [],
    say: '',
    earlier: [],
    rounds: [],
    issues: [],
    omitted: [],
  };
  private readonly options: TurnOptions;
  private readonly can: DeckAbilities;
  /** The deck when the request was sent, and as it is now. */
  private first?: DeckRead;
  private read?: DeckRead;
  private asked = 0;
  private corrections = 0;
  private repairs = 0;
  /** What it was asked about already: the second answer counts. */
  private readonly askedAbout = new Set<Why | 'gone' | 'split'>();
  /** Of answers that went back, the best so far. */
  private best?: Attempt;
  /** An answer to a question that went back for its figures. */
  private doubted?: Attempt & { unknown: string[] };
  /** The answer that went back last. */
  private returned?: string;
  /** What the model thought first of this step, and what it said about the deck. */
  private thought = '';
  private said = '';
  /** An answer that went back, and why. It is over once something is applied. */
  private extra: ChatMessage[] = [];
  /** What is seen to be wrong after the changes, for the model to put right. */
  private problems: string[] = [];
  /** The slides they are on. */
  private open = new Set<string>();
  /** The model is asked to put them right, and for nothing else. */
  private repairing = false;
  /** The operations it has carried out, as they were given, and those it is about to. */
  private readonly carried = new Set<string>();
  private giving: string[] = [];
  /** What this request has done, by slide: changed, made, copied and moved. */
  private readonly edited = new Set<string>();
  /** The objects it has changed. */
  private readonly touched = new Set<string>();
  private readonly made = new Set<string>();
  private readonly copied = new Set<string>();
  /** The texts it has put on slides. */
  private readonly written = new Set<string>();
  private readonly copies = new Set<string>();
  private readonly moved = new Set<string>();
  private promises = 0;
  /** How often it was told of texts that a translation left out. */
  private reminded = 0;
  private wanted: number[] = [];
  /** The selected objects, until the request turns out to mean more. */
  private selection?: Only;
  /** What the person left out of a proposal. */
  private leftOut: string[] = [];
  /** What is proposed and not applied, as later requests know it. */
  private offered?: string;
  private more?: string;
  /** What is still to be taken back, once Undo was pressed. */
  private back?: { steps: Applied['undo']; left: number };

  constructor(options: TurnOptions) {
    this.options = options;
    const { capabilities, remove, copy, write, erase } = options.access;
    this.can = {
      insert: capabilities.insert,
      remove: Boolean(remove),
      reorder: capabilities.reorder,
      backgrounds: Boolean(capabilities.backgrounds),
      copy: Boolean(copy),
      // Undo takes a text off its slide again, and brings a slide back that lost an object.
      write: Boolean(write && erase),
      erase: Boolean(erase && copy && remove),
    };
  }

  private set(next: Partial<TurnState>) {
    this.state = { ...this.state, ...next };
    this.options.onChange(this.state);
  }
  private step(step: Step) {
    this.set({ steps: [...this.state.steps, step] });
  }

  /**
   * Reads the deck and does what is asked, or proposes it. It rejects when it is stopped or
   * something fails. Run again, it goes on from what is done.
   */
  async run(signal: AbortSignal): Promise<void> {
    if (asksNothing(this.options.words)) {
      // Nothing is asked for. A model finds something to do all the same.
      const say = t(
        '不客气。还要改什么，接着说就行。',
        'You’re welcome. Just say what to change next.',
      );
      return this.set({ phase: 'done', say });
    }
    this.set({ phase: 'reading' });
    const { access, editor } = this.options;
    const read = { ...(await readDeck(access)), known: editor.known };
    check(signal);
    if (!this.first) this.selection = selectionFor(read, this.options.words);
    this.first ??= read;
    this.read = read;
    this.extra = [];
    this.repairing = false;
    const { slides } = read.snapshot;
    const deck = {
      slides: slides.length,
      selected: read.selectedSlides.map((id) => slides.findIndex((one) => one.id === id) + 1),
      objects: read.selectedObjects.length,
    };
    this.set({ deck });
    this.step({ kind: 'read', ...deck });
    // Nothing but Undo in words: that is what the button does, too.
    const back = undoAsked(this.options.words);
    const { length } = this.takeable;
    if (back && length && !this.state.rounds.length) {
      await this.takeBack({ id: 'u1', kind: 'undo', requests: Math.min(back, length) });
      return this.set({ phase: 'done', change: undefined });
    }
    await this.goOn(signal);
  }

  private async goOn(signal: AbortSignal): Promise<void> {
    const question = asksOnly(this.options.words);
    while (this.asked < MOST_ROUNDS) {
      const answer = await this.ask(signal, question);
      const { context, automatic } = this.options;
      if (answer.beyond) this.selection = undefined;
      const given = operationsOf(answer);
      if (given.length) {
        answer.changes = this.due(given);
        if (!operationsOf(answer).length && !answer.broken.length) {
          this.more = undefined;
          break;
        }
      }
      await this.complete(slidesNeeded(answer.changes, this.read!));
      check(signal);
      const { selection: only } = this;
      const can = this.abilities;
      const { words: said } = this.options;
      const { named } = this;
      const resolved = resolveChanges(answer.changes, this.read!, {
        context,
        can,
        only,
        titles: asksForTitle(said),
        looks: asksForLooks(said),
        named,
        swap: asksToSwap(said) && named.length === 2 ? named : undefined,
        beside: this.state.rounds.length ? undefined : besideIn(said, this.read!.snapshot),
        clears: GONE.test(said) && !asksToDropSlides(said),
        turns: asksForDirection(said),
        said,
        alike: this.alone === 'numbers' && !named.length && !SOME.test(said),
      });
      resolved.refused.push(...answer.broken);
      if (this.askedAbout.has('gone')) {
        // The slides that are named may go, and none beside them.
        const kept = this.strays(resolved.changes);
        const stay = kept.map((number) => this.read!.snapshot.slides[number - 1].id);
        resolved.changes = resolved.changes.flatMap((one): DeckChange[] => {
          if (one.kind !== 'delete') return [one];
          const slideIds = one.slideIds.filter((id) => !stay.includes(id));
          return slideIds.length ? [{ ...one, slideIds }] : [];
        });
        if (kept.length)
          this.note(() =>
            t(
              `第 ${kept.join('、')} 页保留了：你没有要求删它${kept.length > 1 ? '们' : ''}。`,
              `Slide${kept.length > 1 ? 's' : ''} ${kept.join(', ')} stayed: you didn’t ask to delete ${kept.length > 1 ? 'them' : 'it'}.`,
            ),
          );
      }
      if (this.askedAbout.has('background')) {
        // It was told, and wants it all the same.
        const { length } = resolved.changes;
        resolved.changes = resolved.changes.filter(({ kind }) => kind !== 'background');
        if (resolved.changes.length < length)
          resolved.refused.push('background: nobody asked for another one');
      }
      const { alone } = this;
      if (alone && !only && !question && !this.repairing) {
        // Asked for one more slide, or for the page numbers to go, a small model did away with
        // what other slides say.
        const kept = resolved.changes.filter(this.meets(alone));
        if (kept.length) {
          // Page numbers are put right anyway when slides come or go.
          const number = this.meets('numbers');
          const is = (one: DeckChange) =>
            one.kind === 'text' ? one.text.includes('{page}') : number(one);
          resolved.beyond.push(
            ...resolved.changes.filter((one) => !kept.includes(one) && !is(one)),
          );
          resolved.changes = kept;
          if (alone !== 'numbers')
            resolved.refused = resolved.refused.filter((one) => /^\d+\. (?:add|del)/.test(one));
        }
      }
      const asked = resolved.changes.length;
      resolved.changes = this.fresh(resolved.changes);
      const back = resolved.changes.find(
        (one): one is Extract<DeckChange, { kind: 'undo' }> => one.kind === 'undo',
      );
      if (back && !undoesMore(said)) back.requests = 1;
      if (back && resolved.changes.length + resolved.refused.length > 1) {
        // The rest is about slides as they are once that is taken back.
        Object.assign(resolved, { changes: [back], refused: [], beyond: [], held: 0, saved: 0 });
        answer.more ??= 'the rest of the request';
      }
      if (this.repairing) {
        // Only what is seen to be wrong counts, and a look at the result follows anyway.
        Object.assign(resolved, { refused: [], beyond: [], deck: undefined });
        answer.more = undefined;
      } else Object.assign(resolved, completed(resolved, this.best));
      const { changes } = resolved;
      if (asked && !changes.length) {
        // It goes over what is done: there is nothing left of the request.
        this.more = undefined;
        break;
      }
      if (resolved.deck && !only && !question && !this.wantsDeck) {
        // The slides that are there are to be improved, not to get others beside them.
        if (changes.length) resolved.deck = undefined;
        else if (this.firstTime('apart')) {
          const text =
            'They want the presentation that is open to be improved, not another one beside it. Change its slides with rebuild, set, style and the others. The op deck is only for a presentation of its own; keep it if the request means that.';
          this.sendBack(answer, [{ why: 'apart', text }]);
          continue;
        }
      }
      if (resolved.deck && !only && !question) {
        this.extra = [];
        if (!automatic) {
          this.speak(answer.say);
          this.set({ builder: resolved.deck });
          break;
        }
        const started = Date.now();
        const { words } = this.options;
        const built = await buildDeck({ ...resolved.deck, words }, this.read!, {
          context,
          ask: this.options.request,
          signal,
          progress: (phase) => this.set({ phase }),
          canRemove: this.can.remove,
        });
        this.step({ kind: 'deck', slides: resolved.deck.pages, seconds: secondsSince(started) });
        // It speaks of a deck that is there, so not before.
        this.speak(answer.say);
        this.tell({ ...resolved, changes: built, held: 0, saved: 0 });
        await this.carryOut(built, signal);
        break;
      }
      const problems = this.repairing ? [] : this.foreseen(resolved, answer, question);
      if (question) {
        // It is answered at once. What the model would change waits for a click.
        let take = { answer, resolved, problems, unknown: this.unfounded(answer.say) };
        if (take.unknown.length && this.firstTime('unknown')) {
          const { unknown: figures } = take;
          this.doubted = take;
          this.sendBack(answer, [{ why: 'unknown', text: noSource(figures), figures }]);
          continue;
        }
        // The second answer is no better with such figures, or when it says it did something.
        if (this.doubted && (take.unknown.length || DONE.test(answer.say))) take = this.doubted;
        this.speak(take.answer.say);
        const { unknown } = take;
        if (unknown.length) this.note(() => pleaseCheck(unknown));
        const { changes: proposed } = take.resolved;
        if (proposed.length && !take.problems.length)
          return this.propose(take.answer, proposed, { question });
        if (DONE.test(take.answer.say))
          this.note(() =>
            t('这次只是回答，没有改动演示稿。', 'This is only an answer: the deck wasn’t changed.'),
          );
        this.wanted = take.answer.read;
        if (this.wanted.length && this.promises++ < MOST_PROMISES) continue;
        break;
      }
      // A correction can make things worse. The best answer so far is the one that counts.
      let take: Attempt = { answer, resolved, problems };
      // Word for word the same again: asking once more brings nothing else.
      const stuck = answer.raw === this.returned;
      if (this.best && worse(take, this.best)) take = this.best;
      else if (
        problems.length &&
        !stuck &&
        (this.corrections < MOST_CORRECTIONS || problems.some(({ once }) => once))
      ) {
        this.best = take;
        this.corrections++;
        this.sendBack(answer, problems);
        continue;
      }
      if (await this.settle(take, signal)) return;
      const done = take.resolved.changes.length > 0;
      this.promises = done || this.wanted.length ? 0 : this.promises + 1;
      if (this.promises > MOST_PROMISES || !this.hasMore(done)) {
        this.more = undefined;
        break;
      }
    }
    if (this.more)
      this.note(() =>
        t(
          '这次先做到这里，还没有全部做完。说“继续”就接着做。',
          'That is as far as this goes at once, and not everything is done. Say “go on” to continue.',
        ),
      );
    const left = this.state.rounds.length ? this.untranslated().length : 0;
    if (left)
      this.note(() =>
        t(
          `还有 ${left} 处没有翻译。`,
          `${left} text${left > 1 ? 's aren’t' : ' isn’t'} translated.`,
        ),
      );
    this.set({ phase: 'done', change: undefined });
  }

  /** An answer goes back to the model with what is wrong with it. */
  private sendBack(answer: Answer, problems: Problem[]) {
    const why = [...new Set(problems.map((one) => one.why))];
    const figures = problems.flatMap((one) => one.figures ?? []);
    this.step({ kind: 'returned', why, ...(figures.length && { figures }) });
    this.returned = answer.raw;
    if (!ABOUT_FORM.test(answer.say)) this.said ||= answer.say;
    this.extra = [
      ...this.extra,
      ...correction(
        answer.raw,
        problems.map(({ text }) => text),
      ),
    ];
  }
  /** Whether the model hasn't been asked about something yet. */
  private firstTime(about: Why | 'gone' | 'split'): boolean {
    const { size } = this.askedAbout;
    return this.askedAbout.add(about).size > size;
  }

  /** Does what an answer says and tells the person, or proposes it, and then waits. */
  private async settle({ answer, resolved }: Attempt, signal: AbortSignal): Promise<boolean> {
    const { changes, refused, beyond } = resolved;
    // How an answer was put right is nothing for the person: what it said before is.
    const say = (ABOUT_FORM.test(answer.say) && this.said) || answer.say;
    this.extra = [];
    this.thought = this.said = '';
    this.corrections = 0;
    this.best = undefined;
    // Nothing is done, whatever the answer says.
    const nothing = !changes.length && !this.state.rounds.length;
    // What the person has to say first is no work that is left.
    this.more = nothing && ASKS.test(answer.say) ? undefined : answer.more;
    this.wanted = answer.read;
    const over = !this.more && !this.wanted.length;
    const failed =
      nothing && over && (refused.length > 0 || beyond.length > 0 || DONE.test(answer.say));
    // What is put right afterwards is seen in the thought process. The answer stays the answer.
    if (!this.repairing)
      this.speak(failed ? t('这次没有改动演示稿。', 'Nothing was changed in the deck.') : say);
    const { automatic } = this.options;
    const shrunk = this.shrinks(changes);
    const gone = this.unasked(changes);
    const { data, all } = this.fromNowhere(changes);
    const doubt =
      this.amiss(changes, answer)?.why ??
      (this.alters(changes, all) || (this.madeUp(changes) ? 'quote' : undefined)) ??
      // What was to take the place of these words may be the part that can't be made.
      (refused.length && this.takesAway(changes) ? 'cannot' : undefined);
    const unsure = automatic && data.length ? data : undefined;
    this.tell(resolved, {
      nothing: nothing && over && (failed || asksForChanges(answer)),
      claimed: claims(answer),
      asked: unsure,
    });
    if (!changes.length) return false;
    // What comes after an undo waits for the next answer, and what can't be made may be by then.
    const missed = refused.map((text) => parseInt(text, 10) - 1);
    const back = undoes(changes);
    this.giving = operationsOf(answer)
      .filter((one, i) => (back ? fieldsOf(one).op === 'undo' : !missed.includes(i)))
      .map((one) => JSON.stringify(one));
    if (automatic && !shrunk && !gone.length && !doubt && !unsure) {
      try {
        await this.carryOut(changes, signal);
      } catch (error) {
        // What it says was done isn't.
        if (!this.state.rounds.length) this.set({ say: '' });
        throw error;
      }
      return false;
    }
    this.propose(answer, changes, {
      fewer: shrunk && { from: shrunk.from, to: shrunk.to },
      gone: gone.length ? gone : undefined,
      doubt,
      unsure,
    });
    return true;
  }

  /** Changes wait for the person, and why they do. */
  private propose({ changes: given }: Answer, changes: DeckChange[], why: Partial<TurnState>) {
    const { snapshot: before } = this.read!;
    // “Yes, but in blue” is made of the same operations.
    const operations = JSON.stringify(given);
    this.offered =
      operations.length > MOST_OFFERED
        ? changes.map((one) => noted(one, before)).join('; ')
        : operations;
    this.set({ phase: 'waiting', ...why, proposal: { changes, before } });
  }

  /**
   * The operations of a later answer that are still to be carried out. A model may give its whole
   * answer again, and where a slide went, or two became one, another one has the number by now.
   */
  private due(operations: unknown[]): unknown[] {
    if (!this.state.rounds.length) return operations;
    const { carried, made, open, repairing } = this;
    const { slides } = this.read!.snapshot;
    const named = (title: unknown) =>
      String(title ?? '')
        .trim()
        .toLowerCase();
    const own = new Set(slides.filter(({ id }) => made.has(id)).map(({ title }) => named(title)));
    return operations.flatMap((one): unknown[] => {
      const { op, slides: some, slide, as } = fieldsOf(one);
      if (carried.has(JSON.stringify(one))) return [];
      // Nothing comes or goes to put something right.
      if (repairing && !REPAIRS.includes(String(op))) return [];
      if (op !== 'rebuild') return [one];
      const numbers = [some ?? slide].flat();
      const idOf = (number: unknown) => slides[Number(number) - 1]?.id;
      // Made once more it takes the place of what was made, and of nothing beside it.
      const again =
        [as].flat().every((spec) => own.has(named(fieldsOf(spec).title))) ||
        (numbers.length > 1 && numbers.some((number) => made.has(idOf(number))));
      if (!again && !repairing) return [one];
      const meant = numbers.filter((number) => (again ? made : open).has(idOf(number)));
      return meant.length ? [{ ...(one as object), slide: undefined, slides: meant }] : [];
    });
  }

  /**
   * What of an answer is still to be done. Asked to go on, a model may make a slide once more that
   * it has finished, or add the same one again; and where something has to be put right, it may
   * change other slides on the way. None of that is what the person asked for.
   */
  private fresh(changes: DeckChange[]): DeckChange[] {
    if (!this.state.rounds.length) return changes;
    const { edited, touched, made, copied, moved, open } = this;
    const titles = new Set(this.read!.snapshot.slides.map(({ title }) => title.trim()));
    const again = (one: DeckChange): boolean => {
      switch (one.kind) {
        case 'edit':
          return touched.has(objectOf(one.patch)) && !open.has(one.patch.slideId);
        case 'background':
          return edited.has(one.slideId) && !open.has(one.slideId);
        case 'rebuild':
          return one.slideIds.every((id) => (edited.has(id) || made.has(id)) && !open.has(id));
        case 'add':
          return one.made.slides.every(({ title }) => titles.has(title.trim()));
        case 'copy':
          return copied.has(one.slideId);
        case 'text':
          return this.written.has(one.text);
        case 'erase':
          return made.has(one.slideId);
        case 'move':
          return one.slideIds.every((id) => moved.has(id));
        case 'undo':
          return this.state.rounds.some(({ changes: made }) => undoes(made));
        case 'delete':
          return false;
      }
    };
    if (this.repairing) return changes.filter((one) => slidesOf(one).some((id) => open.has(id)));
    // An edit of a finished slide may go with others, such as one size for all titles.
    const left = changes.filter((one) => EDITS.includes(one.kind) || !again(one));
    return left.every(again) ? [] : left;
  }

  /** Tells the person something, once. */
  private note(...notes: (() => string)[]) {
    const { omitted } = this.state;
    const said = new Set(omitted.map((note) => note()));
    this.set({ omitted: [...omitted, ...notes.filter((note) => !said.has(note()))] });
  }

  /** Whether to ask again. */
  private hasMore(changed: boolean): boolean {
    const { snapshot } = this.read!;
    const issues = changed ? this.seen() : [];
    this.problems = issues.map((issue) => told(issue, snapshot));
    this.open = new Set(issues.map(({ slideId }) => slideId));
    const repair = this.problems.length > 0 && this.repairs < MOST_REPAIRS;
    this.repairing = repair && !this.more;
    if (this.repairing) this.repairs++;
    if (!this.more && !this.wanted.length && !repair) {
      const left = this.untranslated();
      if (left.length && this.reminded++ < MOST_PROMISES)
        this.more = `not translated yet: ${left.slice(0, 60).join(', ')}`;
    }
    return Boolean(this.more) || repair || this.wanted.length > 0;
  }
  /** Texts that a request for a translation is about and that aren't translated. */
  private untranslated(): string[] {
    const { words } = this.options;
    const [first, now] = [this.first!, this.read!.snapshot];
    const { slides } = first.snapshot;
    const into = translationInto(words, slides.map(slideText).join('\n'));
    if (!into) return [];
    const named = namedIn(words, first.snapshot).map((n) => slides[n - 1].id);
    const { selection: only } = this;
    const all = slideScope(words) === 'all' || !first.selectedSlides.length;
    const about = named.length
      ? named
      : only
        ? [only.slideId]
        : all
          ? now.slideIds
          : first.selectedSlides;
    return now.slides.flatMap(({ id, index, shapes }) =>
      about.includes(id)
        ? shapes
            .filter(({ id: own, text }) => (!only || only.shapeIds.includes(own)) && text)
            .filter(({ text }) => isForeign(text!, into))
            .map(({ id: own }) => `slide ${index + 1} #${own}`)
        : [],
    );
  }
  /** What has become of the request so far, once there is something to say. */
  private get progress(): Progress | undefined {
    const done = [
      ...this.state.rounds.flatMap(({ changes, before }) =>
        changes.map((change) => noted(change, before)),
      ),
      ...this.leftOut.map(leftOut),
    ];
    const { more: next, problems } = this;
    return done.length || next || problems.length || this.wanted.length
      ? { done, next, problems }
      : undefined;
  }

  /**
   * Reads slides in full that were only read quickly. They haven't been changed yet, so this is
   * how they were when the request was sent, too.
   */
  private async complete(numbers: number[]) {
    const { access } = this.options;
    const read = await completeSlides(access, this.read!, numbers);
    if (read === this.read) return;
    this.read = read;
    const now = new Map(read.snapshot.slides.map((slide) => [slide.id, slide]));
    const first = this.first!;
    this.first = {
      ...first,
      snapshot: {
        ...first.snapshot,
        slides: first.snapshot.slides.map((slide) =>
          slide.brief ? (now.get(slide.id) ?? slide) : slide,
        ),
      },
    };
  }

  private speak(say: string) {
    const { say: before, earlier, rounds } = this.state;
    if (!say) return;
    this.set({
      say,
      ...(before && before !== say && rounds.length && { earlier: [...earlier, before] }),
    });
  }

  private async ask(signal: AbortSignal, question: boolean): Promise<Answer> {
    const { words, context, automatic, turns, request } = this.options;
    await this.complete([...this.wanted, ...this.named]);
    for (let misses = 0; ; misses++) {
      check(signal);
      this.set({ phase: 'thinking', change: undefined });
      this.asked++;
      const messages = deckMessages({
        words,
        read: this.read!,
        context,
        can: this.abilities,
        automatic,
        turns,
        progress: this.progress,
        wanted: this.wanted,
        named: this.named,
        only: Boolean(this.selection),
        question,
      });
      const started = Date.now();
      let raw: string;
      try {
        raw = await request([...messages, ...this.extra], signal);
      } catch (error) {
        if (!(error instanceof ModelError) || error.cut === undefined || misses >= 2) throw error;
        this.extra = [
          ...this.extra,
          { role: 'assistant', content: '…' },
          { role: 'user', content: TOO_LONG },
        ];
        continue;
      }
      check(signal);
      const answer = readAnswer(raw);
      if (answer) {
        const { think } = answer;
        // Asked again, a model may think the same, or of the form it was told to keep.
        const again = this.thought && think.startsWith(this.thought.slice(0, 24));
        const text = this.extra.length && (again || ABOUT_FORM.test(think)) ? '' : think;
        this.thought ||= think;
        this.step({ kind: 'thought', text, seconds: secondsSince(started) });
        return answer;
      }
      this.step({ kind: 'misread' });
      if (misses >= 2)
        throw new Error(
          t(
            '模型的回答无法使用。请重试，或换一个模型。',
            'The model’s answer can’t be used. Try again, or choose another model.',
          ),
        );
      this.extra = [...this.extra, ...misread(raw)];
    }
  }

  /** Tells the person what became of changes the model asked for, where it isn't as they read. */
  private tell(
    resolved: Resolved,
    {
      nothing = false,
      claimed = false,
      asked = [],
    }: {
      /** Nothing was changed at all. */
      nothing?: boolean;
      /** And yet the answer says that something was. */
      claimed?: boolean;
      /** Figures that the person is asked about anyway. */
      asked?: string[];
    } = {},
  ) {
    const { changes, refused, beyond, deck, held, saved } = resolved;
    const only = this.selection;
    const objects = only?.shapeIds.length ?? 0;
    const more = beyond.length + (only && deck ? 1 : 0);
    const notes: (() => string)[] = [];
    if (more && !only)
      notes.push(() => {
        const [zh, en] =
          this.alone === 'new'
            ? ['只加新页，没有采用对其他页', 'Only new slides.']
            : this.alone === 'gone'
              ? ['只删要删的页，没有采用对其他页', 'Only the slides that were to go.']
              : ['只改页码，没有采用对其他内容', 'Only the page numbers.'];
        return t(
          `${zh}的 ${more} 项改动。`,
          `${en} ${more} change${more > 1 ? 's' : ''} to anything else ${more > 1 ? 'were' : 'was'} left out.`,
        );
      });
    if (more && only)
      notes.push(() =>
        t(
          `只改选中的 ${objects} 个对象，没有采用对其他内容的 ${more} 项改动。`,
          `Only the ${objects} selected object${objects > 1 ? 's' : ''}. ${more} change${more > 1 ? 's' : ''} to anything else ${more > 1 ? 'were' : 'was'} left out.`,
        ),
      );
    const n = refused.length;
    const few = refused.some((text) => text.includes('a few words of a text'));
    if (few)
      notes.push(() =>
        t(
          '一段文字里的几个字还不能单独设置格式。可以把整段设成这个样子，或者在 PowerPoint 里选中那几个字来改。',
          'A few words of a text can’t get a look of their own here yet. The whole text can, or select the words in PowerPoint.',
        ),
      );
    if (n && !few)
      notes.push(() =>
        nothing
          ? t(
              '模型给出的改动做不到。换个说法再试一次，或者换一个模型。',
              'The model’s changes can’t be made. Put it another way, or try another model.',
            )
          : t(
              `有 ${n} 项改动做不到，已略过。`,
              `${n} change${n > 1 ? 's' : ''} couldn’t be made and ${n > 1 ? 'were' : 'was'} left out.`,
            ),
      );
    if (nothing && !n && !more)
      notes.push(() =>
        claimed
          ? t(
              '模型说做好了，却没有给出改动。再试一次，或者换一个模型。',
              'The model says it is done, but gave no changes. Try again, or try another model.',
            )
          : t(
              '已经是这样，没有需要改的地方。',
              'It is like that already: there was nothing to change.',
            ),
      );
    if (held)
      notes.push(() =>
        t(
          `有 ${held} 处放不下要求的字号，用了放得下的最大字号。`,
          `${held} text${held > 1 ? 's' : ''} got the largest size that fits instead of the one asked for.`,
        ),
      );
    if (saved)
      notes.push(() =>
        t(
          '原页上没有放进新页的内容，写在了新页的备注里。',
          'What isn’t on the new slide any more is in its notes.',
        ),
      );
    const lost = this.lost(changes);
    if (lost.length)
      notes.push(() => {
        const [some, more] = [lost.slice(0, 5).join(t('、', ', ')), lost.length - 5];
        return t(
          `这些数字从演示稿里不见了，请核对：${some}${more > 0 ? ` 等 ${lost.length} 个` : ''}。`,
          `Gone from the deck now, please check: ${some}${more > 0 ? ` and ${more} more` : ''}.`,
        );
      });
    const { all } = this.fromNowhere(changes);
    const unknown = all.filter((one) => !asked.includes(one));
    if (unknown.length) notes.push(() => pleaseCheck(unknown));
    const added = this.unheard(changes);
    if (added.length)
      notes.push(() => {
        const some = added.slice(0, 3).map((one) => `“${one}”`);
        const more = added.length - some.length;
        return t(
          `这些说法原来没有，请核对：${some.join('')}${more ? ` 等 ${added.length} 处` : ''}。`,
          `This wasn’t said before, please check: ${some.join(', ')}${more ? ` and ${more} more` : ''}.`,
        );
      });
    if (notes.length) this.note(...notes);
  }

  /** What is wrong with changes before any of them is made. */
  private foreseen(
    { changes, refused, beyond, deck }: Resolved,
    answer: Answer,
    question: boolean,
  ): Problem[] {
    const only = this.selection;
    const { snapshot } = this.read!;
    const number = (id: string) => snapshot.slides.findIndex((slide) => slide.id === id) + 1;
    const next = afterChanges(snapshot, changes);
    // A copy is held against the slide it is from.
    const copies = changes.filter((one) => one.kind === 'copy' && one.patches);
    const start = afterChanges(
      snapshot,
      copies.map((one) => ({ ...one, patches: undefined })),
    );
    const onCopies = copies.map(({ id }) => id);
    const wider = [...beyond.map((one) => noted(one, snapshot)), ...(deck ? ['a deck'] : [])];
    const problems: Problem[] = [
      ...refused.map((text): Problem => ({ why: 'cannot', text })),
      ...(only && wider.length
        ? [
            {
              why: 'beyond' as const,
              text: `Only the selected objects may change (slide ${number(only.slideId)}: ${only.shapeIds.map((id) => `#${id}`).join(', ')}), but these go further: ${wider.join('; ')}. Leave them out. If the request clearly means more than the selection, answer with all changes and "beyond": true.`,
            },
          ]
        : []),
      ...reviewDeck(start, next, [...edited(changes), ...onCopies]).map((issue): Problem => ({
        why: 'looks',
        about: `${issue.slideId}/${issue.shapeId}`,
        text: `${onCopies.includes(issue.slideId) ? 'on the copy: ' : ''}${told(issue, next)}`,
      })),
    ];
    const lost = this.lost(changes);
    if (lost.length && this.firstTime('lost'))
      problems.push({
        once: true,
        why: 'lost',
        text: `These figures would be gone from the deck: ${lost.join(', ')}. Put them back, unless the person asked for that.`,
      });
    const { rounds } = this.state;
    if (!rounds.length && !answer.read.length && claims(answer) && this.firstTime('empty'))
      problems.push({
        once: true,
        why: 'empty',
        text: 'You say that something was done, but changes was empty. Give the operations, or say that nothing was changed.',
      });
    // What a question brings up is only proposed.
    const shrunk = question ? undefined : this.shrinks(changes);
    if (shrunk && this.firstTime('fewer'))
      problems.push({
        once: true,
        why: 'fewer',
        text: `The ${shrunk.from} slides would become ${shrunk.to}, though nobody asked for fewer. Keep a slide for each message: ${shrunk.titles.slice(0, 20).join(', ')}.`,
      });
    const gone = question || shrunk ? [] : this.unasked(changes);
    if (gone.length && this.firstTime('gone'))
      problems.push({
        once: true,
        why: 'fewer',
        text: `Nobody asked to delete slide ${gone.join(', ')}. Leave ${gone.length > 1 ? 'them' : 'it'} in the deck, unless the request means it. Something on a slide is taken away with the op remove.`,
      });
    const odd = question ? undefined : this.amiss(changes, answer);
    if (odd && this.firstTime(odd.why)) problems.push({ once: true, ...odd });
    const [alone] = changes;
    if (
      !question &&
      changes.length === 1 &&
      alone.kind === 'rebuild' &&
      alone.slideIds.length === 1 &&
      alone.made.slides.length > 1 &&
      !SPLIT.test(this.meant) &&
      this.firstTime('split')
    )
      problems.push({
        once: true,
        why: 'number',
        text: `Slide ${number(alone.slideIds[0])} would become ${alone.made.slides.length} slides, and nobody asked for that. Give one slide in "as", unless it can’t hold what the old one says.`,
      });
    if (!question && this.madeUp(changes) && this.firstTime('quote'))
      problems.push({
        once: true,
        why: 'quote',
        text: 'Nobody has said what the words are. Never make up a quote, least of all in somebody’s name: ask for the words, or keep a place for them, such as “[Quote to be added]”.',
      });
    const fills = !question && changes.some(({ kind }) => kind === 'background');
    if (fills && !LOOK.test(this.meant) && this.firstTime('background'))
      problems.push({
        once: true,
        why: 'background',
        text: 'Nobody asked for another background. Leave it out. If the request can’t be done here, say so.',
      });
    const { all: unknown } = this.fromNowhere(changes);
    if (unknown.length && this.firstTime('unknown'))
      problems.push({ once: true, why: 'unknown', text: noSource(unknown), figures: unknown });
    const { named } = this;
    // Numbers are those of the deck as it is. Where a copy will be, another slide is now.
    for (const one of changes) {
      if (one.kind !== 'copy' || one.patches) continue;
      const at = snapshot.slides[one.afterId ? number(one.afterId) : 0];
      if (!at || named.includes(at.index + 1) || !edited(changes).includes(at.id)) continue;
      if (this.firstTime('other'))
        problems.push({
          once: true,
          why: 'other',
          text: `slide ${at.index + 1} is “${at.title}”, not the copy of slide ${number(one.slideId)}. What is to be different on the copy goes in the set of its duplicate. Keep the change only if “${at.title}” itself is meant.`,
        });
    }
    return problems;
  }

  /** What of the request changes don't keep to, as far as that shows: which slides, and how many. */
  private amiss(changes: DeckChange[], { more }: Answer): { why: Why; text: string } | undefined {
    if (!changes.length) return undefined;
    const { words } = this.options;
    const { slides } = this.read!.snapshot;
    const { named } = this;
    if (this.alone === 'numbers' && !changes.some(this.meets('numbers')))
      return {
        why: 'numbers',
        text: 'The request is about the page numbers, and nothing of this is. They are listed as number: style them with "role":"number", take them off with "object":"number", and put them on slides with the op text and {page}.',
      };
    const { length } = this.after(changes);
    const first = !this.state.rounds.length;
    if (first && TOGETHER.test(words) && length >= slides.length)
      return {
        why: 'together',
        text: `The deck would still have ${length} slides, though some are to be put together. That is one rebuild with all of them in "slides" and exactly one slide in "as": {"op":"rebuild","slides":[${named.join(',') || '…'}],"as":[SLIDE]}. It needs no other operation.`,
      };
    const count = more ? undefined : slidesWanted(words);
    if (count && (length > count.most || length < (count.least ?? 0)))
      return {
        why: 'number',
        text: `The deck would have ${length} slides, and ${count.least ? '' : 'at most '}${count.most} are asked for, the cover included.`,
      };
    const others = changes.every(
      ({ kind }) => kind === 'add' || (kind === 'copy' && !COPY.test(words)),
    );
    if (first && named.length && others && !NEW_SLIDE.test(words))
      return {
        why: 'beside',
        text: `The request is about slide ${named.join(', ')} itself, and this only puts others beside it. Change what is there with set, or make it again with all that is on it: {"op":"rebuild","slides":[${named.join(',')}],"as":[SLIDE]}, and to split it “as” may hold two slides.`,
      };
    // Where the slide that is named is all that it is about, something has to be done to it.
    const all = [OTHERS, ALIKE, SEVERAL].some((other) => other.test(words));
    const about = new Set(
      changes.flatMap((one) => {
        const at = (id?: string) => slides.findIndex((slide) => slide.id === id) + 1;
        // Or beside it: after it, or before it.
        const beside = one.kind === 'add' || one.kind === 'move' || one.kind === 'copy';
        const after = beside ? at(one.afterId) : undefined;
        return [...slidesOf(one).map(at), ...(after === undefined ? [] : [after, after + 1])];
      }),
    );
    if (first && named.length && !all && !named.some((number) => about.has(number))) {
      const which = named.map((n) => `slide ${n} “${slides[n - 1].title.trim()}”`).join(', ');
      return {
        why: 'other',
        text: `The request is about ${which}, and nothing of this is: these change slide ${[...about].join(', ') || 'none'}. Change the one that is meant.`,
      };
    }
    return undefined;
  }
  /** What the request is about and nothing else: page numbers, new slides, or those to go. */
  private get alone(): Alone | undefined {
    const { words } = this.options;
    if (speaksOfNumbers(words))
      return SEVERAL.test(words) || /[和与及、&]|还有|\bplus\b/i.test(words)
        ? undefined
        : 'numbers';
    return slidesAlone(words);
  }
  /** Tells whether a change is about that. */
  private meets(alone: Alone): (change: DeckChange) => boolean {
    if (alone === 'gone') return ({ kind }) => kind === 'delete' || kind === 'undo';
    if (alone === 'new')
      return (one) => {
        const about = slidesOf(one);
        const own = about.every((id) => this.made.has(id) || this.copies.has(id));
        return ['add', 'copy', 'undo'].includes(one.kind) || (about.length > 0 && own);
      };
    // Numbers are those that were put there here, and what looks like one.
    const { snapshot } = this.read!;
    const { height } = snapshot.size ?? { height: 540 };
    const numbers = pageNumbers(snapshot);
    const is = (slideId: string, shapeId: string) => {
      const slide = snapshot.slides.find(({ id }) => id === slideId);
      const shape = slide?.shapes.find(({ id }) => id === shapeId);
      if (!slide || !shape) return false;
      const text = shape.text?.trim() ?? '';
      const atEdge = shape.top + shape.height < height * 0.15 || shape.top > height * 0.85;
      return (
        shape.role === 'footer' ||
        shape === numberOf(slide, numbers) ||
        isNumbering(String(slide.index + 1), text) ||
        (atEdge && /\d/.test(text) && text.length < 20)
      );
    };
    return (one) => {
      if (one.kind === 'edit') return is(one.patch.slideId, one.patch.shapeId);
      if (one.kind === 'erase') return one.shapeIds.every((id) => is(one.slideId, id));
      return one.kind === 'text' || one.kind === 'undo';
    };
  }
  /** The slides that the request names in the deck as it was, by the numbers they have now. */
  private get named(): number[] {
    const [{ slides }, now] = [this.first!.snapshot, this.read!.snapshot];
    return namedIn(this.options.words, this.first!.snapshot)
      .map((number) => now.slideIds.indexOf(slides[number - 1].id) + 1)
      .filter(Boolean);
  }

  /** The request, and with a yes what it agrees to. */
  private get meant(): string {
    const { words, turns } = this.options;
    const before = YES.test(words) ? turns[turns.length - 1]?.say : undefined;
    return before ? `${words}\n${before}` : words;
  }
  /** It is about a presentation of its own, or there is none yet. */
  private get wantsDeck(): boolean {
    const read = this.read!;
    return !read.snapshot.slides.length || isBlank(read) || asksForDeck(this.meant);
  }
  /** Whether slides may go. */
  private get mayGo(): boolean {
    return asksToDropSlides(this.meant) || FEWER.test(this.meant.replace(NAMED, '…'));
  }
  /** The slides, by number, that would be deleted though nobody asked for it. */
  private unasked(changes: DeckChange[]): number[] {
    return this.mayGo ? this.strays(changes) : this.deleted(changes);
  }
  /**
   * Those of them that aren't among the slides that the request names, which are those of the deck
   * as it was: once a slide is gone, another one has its number.
   */
  private strays(changes: DeckChange[]): number[] {
    const { words } = this.options;
    const [first, { slides }] = [this.first!.snapshot, this.read!.snapshot];
    const others = OTHERS.test(words);
    const named = others ? [] : namedIn(words, first).map((n) => first.slides[n - 1].id);
    // A model that goes on may give the same once more. What was to go has gone by then.
    const count = slidesWanted(words);
    const over =
      this.state.rounds.some(({ changes: made }) => made.some(({ kind }) => kind === 'delete')) &&
      !(count && slides.length > count.most);
    if (!named.length && !over) return [];
    return this.deleted(changes).filter((number) => !named.includes(slides[number - 1].id));
  }
  private deleted(changes: DeckChange[]): number[] {
    const gone = changes.flatMap((one) => (one.kind === 'delete' ? one.slideIds : []));
    return this.read!.snapshot.slides.flatMap(({ id, index }) =>
      gone.includes(id) ? [index + 1] : [],
    );
  }

  /** How many slides there would be, and which ones would go or become fewer. */
  private after(changes: DeckChange[]): { length: number; gone: Set<string> } {
    const gone = new Set<string>();
    let to = this.read!.snapshot.slides.length;
    for (const one of changes) {
      if (one.kind === 'add') to += one.made.slides.length;
      if (one.kind === 'copy') to++;
      const made =
        one.kind === 'delete'
          ? 0
          : one.kind === 'rebuild' && !one.keep
            ? one.made.slides.length
            : undefined;
      if (made === undefined) continue;
      const { slideIds } = one as { slideIds: string[] };
      to += made - slideIds.length;
      if (made < slideIds.length) slideIds.forEach((id) => gone.add(id));
    }
    return { length: to, gone };
  }
  /** What would become of the deck when less than half of it stayed, and nobody asked for that. */
  private shrinks(
    changes: DeckChange[],
  ): { from: number; to: number; titles: string[] } | undefined {
    const { slides } = this.read!.snapshot;
    const { length: from } = slides;
    const { length: to, gone } = this.after(changes);
    if (!gone.size || from - to < 4 || to >= from / 2 || this.mayGo) return undefined;
    const titles = slides.filter(({ id }) => gone.has(id)).map(({ title }) => `“${title}”`);
    return { from, to, titles };
  }

  /** Figures that would be gone from the deck. What is asked to go takes its own with it. */
  private lost(changes: DeckChange[]): string[] {
    const { snapshot } = this.read!;
    const emptied = GONE.test(this.options.words)
      ? changes.flatMap((one) =>
          one.kind === 'edit' && one.patch.text === ''
            ? [objectOf(one.patch)]
            : one.kind === 'erase'
              ? one.shapeIds.map((shapeId) => `${one.slideId}/${shapeId}`)
              : [],
        )
      : [];
    const repeated = repeatedKeys(snapshot);
    const gone = new Set(changes.flatMap((one) => (one.kind === 'delete' ? one.slideIds : [])));
    const replaced = new Set(
      changes.flatMap((one) => (one.kind === 'rebuild' && !one.keep ? one.slideIds : [])),
    );
    const without = (deck: PresentationSnapshot, ids: Set<string>) => ({
      ...deck,
      slides: deck.slides
        .filter(({ id }) => !ids.has(id))
        .map((slide) => ({
          ...slide,
          shapes: slide.shapes.filter(({ id }) => {
            const key = `${slide.id}/${id}`;
            return !emptied.includes(key) && !repeated.has(key);
          }),
        })),
    });
    const written = changes.flatMap((one) =>
      one.kind === 'add' || one.kind === 'rebuild' ? [wordsOf(one.made)] : [],
    );
    return lostFigures(
      without(snapshot, gone),
      without(without(afterChanges(snapshot, changes), gone), replaced),
      written.join('\n'),
    );
  }

  /** All that a figure can be from: the messages, the slides, the files and charts made here. */
  private get sources(): string[] | undefined {
    const { words, turns, context } = this.options;
    // What the model reads in a picture can't be looked up here.
    if (context.includeImages && context.materials.some(({ image }) => image)) return undefined;
    const { snapshot, details, known } = this.read!;
    const shown = [...this.first!.snapshot.slides, ...snapshot.slides].map(slideText);
    return [
      words,
      ...turns.flatMap((turn) => [turn.words, turn.say]),
      ...shown,
      ...(details?.tables ?? []).flatMap(({ rows }) => tableParts(rows)),
      ...[...(known?.values() ?? [])].flatMap(({ chart, notes }) => [
        ...tableParts(chart?.rows ?? []),
        ...(notes?.split('\n') ?? []),
      ]),
      ...partsOf(context.materials),
    ];
  }
  /** Figures in an answer to a question that nothing the model was shown accounts for. */
  private unfounded(say: string): string[] {
    const { sources } = this;
    if (!sources) return [];
    // It was shown sizes and places as well, and may speak of them.
    const looks = deckListing(this.read!).text.match(/\d+(?:\.\d+)?/g) ?? [];
    return unknownFigures(say, [...sources, ...looks], 'talk');
  }
  /** The same in new words and slides: those of charts and tables, and all of them. */
  private fromNowhere(changes: DeckChange[]): { data: string[]; all: string[] } {
    const made = changes.flatMap((one) =>
      one.kind === 'add' || one.kind === 'rebuild' ? [one.made] : [],
    );
    const edits = changes.flatMap((one) =>
      one.kind === 'text' ? [one.text] : patchesOf(one).map(({ text }) => text ?? ''),
    );
    const { sources } = this;
    if (!sources) return { data: [], all: [] };
    const data = unknownFigures(made.map(dataOf).join('\n'), sources, 'data');
    const said = unknownFigures([...edits, ...made.map(wordsOf)].join('\n'), [...sources, ...data]);
    return { data, all: [...data, ...said.filter((one) => !data.includes(one))] };
  }
  /** Whether texts are emptied, or slides go, though nobody asked for something to go. */
  private takesAway(changes: DeckChange[]): boolean {
    if (GONE.test(this.meant) || this.mayGo) return false;
    const { snapshot } = this.read!;
    return changes.some(
      (one) =>
        one.kind === 'delete' ||
        patchesOf(one).some((patch) => patch.text === '' && shapeOf(snapshot, patch)?.text?.trim()),
    );
  }
  /** Whether a text gets figures from nowhere in place of its own, and nobody asked for others. */
  private alters(changes: DeckChange[], unknown: string[]): 'figures' | false {
    if (!unknown.length || CONVERTS.test(this.meant)) return false;
    const lost = this.lost(changes);
    const has = (text: string, some: string[]) =>
      extractFigures(text).some(({ shown }) => some.includes(shown));
    const { snapshot } = this.read!;
    return (
      lost.length > 0 &&
      changes.flatMap(patchesOf).some((patch) => {
        const was = shapeOf(snapshot, patch)?.text ?? '';
        return patch.text !== undefined && has(was, lost) && has(patch.text, unknown);
      }) &&
      'figures'
    );
  }

  /**
   * Statements that slides say now and nothing the model was shown does. In a slide that is new
   * they are what was asked for, unless it is to say what the deck or a file says; and a title
   * says the point in words of its own.
   */
  private unheard(changes: DeckChange[]): string[] {
    const { sources } = this;
    if (!sources || namesLanguage(this.options.words)) return [];
    const { snapshot } = this.read!;
    const said = changes.flatMap((one) => {
      if (one.kind === 'rebuild' || (one.kind === 'add' && FROM_HERE.test(this.options.words)))
        return one.made.slides.flatMap(statementsOf);
      if (one.kind === 'text') return [one.text];
      return patchesOf(one)
        .filter((patch) => shapeOf(snapshot, patch)?.role !== 'title')
        .map(({ text }) => text ?? '');
    });
    return [...new Set(unheardOf(said, sources))];
  }

  /** Whether a quote is asked for, and there are new words for it that nobody has said. */
  private madeUp(changes: DeckChange[]): boolean {
    const { sources } = this;
    if (!sources || !QUOTE.test(this.options.words)) return false;
    const plain = (text: string) => text.toLowerCase().replace(/[\s“”"'‘’「」『』.,，。!！]+/g, '');
    const known = plain(sources.join('\n'));
    const said = changes.flatMap((one) => {
      if (one.kind === 'text') return [one.text];
      if (one.kind === 'add' || one.kind === 'rebuild')
        return one.made.slides.flatMap((slide) => [slide.title, ...statementsOf(slide)]);
      return patchesOf(one).map(({ text }) => text ?? '');
    });
    // With no words given, all that is new was made up, whatever it sounds like.
    const given = /[“"「『‘][^”"」』’]{4,}[”"」』’]|[:：]\s*\S{4,}/.test(this.options.words);
    const lines = said
      .flatMap((text) => text.split(/\r\n?|[\n\v]/))
      .filter((line) => {
        const long = /[\u3400-\u9fff]/.test(line) ? line.length >= 8 : line.split(/\s+/).length > 4;
        return long && !OPEN.test(line);
      });
    if (
      given ? unheardOf(lines, sources).length : lines.some((line) => !known.includes(plain(line)))
    )
      return true;
    return said.some((text) =>
      [...text.matchAll(/“([^”]{8,})”|"([^"]{8,})"|「([^」]{4,})」/g)].some(([, a, b, c]) => {
        const words = a ?? b ?? c;
        return !OPEN.test(words) && !known.includes(plain(words));
      }),
    );
  }

  /** What is wrong on the slides changed so far, that wasn't when the request was sent. */
  private seen() {
    const changed = this.state.rounds.flatMap(({ changes }) => edited(changes));
    return reviewDeck(this.first!.snapshot, this.read!.snapshot, changed);
  }

  /** What this PowerPoint can do, and whether there is something to take back. */
  private get abilities(): DeckAbilities {
    return { ...this.can, undo: this.takeable.length > 0 };
  }
  /** Earlier requests whose changes are still there, the latest first. */
  private get takeable(): DeckTurn[] {
    return [...(this.options.earlier ?? [])].reverse().filter((turn) => turn.canUndo);
  }
  /** Whether what this request changed is still there and can be taken back. */
  get canUndo(): boolean {
    const { rounds, undone } = this.state;
    return !undone && rounds.some(({ applied }) => applied.undo.length > 0);
  }
  private async takeBack(change: DeckChange & { kind: 'undo' }) {
    const { access, editor } = this.options;
    const { snapshot: before } = this.read!;
    this.set({ phase: 'changing', change });
    const turns = this.takeable.slice(0, change.requests);
    for (const turn of turns) await turn.undo();
    const read = { ...(await readDeck(access)), known: editor.known };
    // What comes after it is held against the deck as it is now.
    this.read = this.first = read;
    const requests = turns.length;
    const nothing = { left: [], differs: [], skipped: [], kept: [], fixed: [], undo: [] };
    const applied = { read, made: {}, ...nothing };
    this.set({
      phase: 'checking',
      change: undefined,
      rounds: [...this.state.rounds, { changes: [{ ...change, requests }], before, applied }],
    });
    this.step({ kind: 'undone', requests });
    const left = turns.reduce((sum, { state }) => sum + (state.undone?.left ?? 0), 0);
    // The model hasn't seen what came back, and it may say anything of it.
    if (!this.more)
      this.set({
        say: left ? '' : t('页面和那之前一样。', 'The slides are as they were before that.'),
      });
    if (left)
      this.note(() =>
        t(
          `有 ${left} 处后来改过或无法还原，保持原样。`,
          `${left === 1 ? '1 value was' : `${left} values were`} changed since or can’t be restored, and stay.`,
        ),
      );
  }

  private async carryOut(changes: DeckChange[], signal: AbortSignal) {
    for (const one of changes) if (one.kind === 'undo') return this.takeBack(one);
    const before = this.read!;
    const { access, editor } = this.options;
    this.set({ phase: 'changing', change: undefined });
    const applied = await editor.apply(before, changes, {
      signal,
      progress: (_kind, change) => this.set({ phase: 'changing', change }),
    });
    this.read = { ...applied.read, known: editor.known };
    const whole = applied.failed === undefined && !applied.stopped;
    if (whole) this.giving.forEach((one) => this.carried.add(one));
    if (this.repairing && whole && this.seen().length > this.state.issues.length) {
      // It was to put something right, and there is more to see now: better as it was.
      await editor.undo(applied.undo);
      this.read = { ...(await readDeck(access)), known: editor.known };
      this.repairs = MOST_REPAIRS;
      return;
    }
    // Only what was done is shown, and told to the model when it goes on.
    const done = changes.filter(({ id }) => !applied.skipped.includes(id));
    const { snapshot: was } = before;
    this.set({
      phase: 'checking',
      change: undefined,
      ...(done.length && {
        rounds: [...this.state.rounds, { changes: done, before: was, applied }],
      }),
    });
    const at = (id: string) => was.slides.findIndex((slide) => slide.id === id) + 1;
    for (const { slideId, why } of applied.fixed) {
      const number = at(slideId);
      // The slide that was to take its place is there, or it is as it was.
      const beside = done.some(
        (one) => 'slideIds' in one && applied.made[one.id] && one.slideIds.includes(slideId),
      );
      this.note(() =>
        beside
          ? t(
              `第 ${number} 页的原页还在，新页在它后面。${uiMessage(why)}`,
              `Slide ${number} is still there, before the new one. ${uiMessage(why)}`,
            )
          : t(`第 ${number} 页：${uiMessage(why)}`, `Slide ${number}: ${uiMessage(why)}`),
      );
    }
    for (const id of applied.kept) {
      const number = at(id);
      this.note(() =>
        t(
          `第 ${number} 页在读取后改过，所以原页保留，新页在它后面。`,
          `Slide ${number} was changed after it was read, so it stays, before the new one.`,
        ),
      );
    }
    for (const one of done) this.remember(one, applied.made[one.id] ?? []);
    const { snapshot } = this.read;
    const issues = this.seen();
    this.set({ issues: issues.map((issue) => tellIssue(issue, snapshot)) });
    if (done.length) this.step({ kind: 'made', changes: done.length, issues: issues.length });
    // PowerPoint shows another slide where the selected one was replaced.
    const [selected] = before.selectedSlides;
    const again = done.find(
      (one) =>
        (one.kind === 'rebuild' && !one.keep && one.slideIds.includes(selected)) ||
        (one.kind === 'erase' && one.slideId === selected),
    );
    const [shown] = (again && applied.made[again.id]) || [];
    if (shown) await this.options.access.focus?.(shown).catch(() => undefined);
    if (applied.failed !== undefined) throw applied.failed;
    if (applied.stopped) check(signal);
  }

  /** Notes which slides a change was about, and which it made. */
  private remember(change: DeckChange, made: string[]) {
    if (change.kind === 'copy') {
      this.copied.add(change.slideId);
      return made.forEach((id) => this.copies.add(id));
    }
    if (EDITS.includes(change.kind)) slidesOf(change).forEach((id) => this.edited.add(id));
    if (change.kind === 'edit') this.touched.add(objectOf(change.patch));
    if (change.kind === 'text') this.written.add(change.text);
    if (change.kind === 'move') change.slideIds.forEach((id) => this.moved.add(id));
    made.forEach((id) => this.made.add(id));
  }

  /** Notes which changes of a proposal aren't ticked. */
  leave(left: string[]) {
    const { proposal } = this.state;
    if (proposal) this.set({ proposal: { ...proposal, left } });
  }
  /** Those that are. */
  get chosen(): string[] {
    const { changes = [], left } = this.state.proposal ?? {};
    return changes.map(({ id }) => id).filter((id) => !left?.includes(id));
  }

  /** Applies what the person chose of a proposal, and goes on with what is left. */
  async apply(ids: string[], signal: AbortSignal): Promise<void> {
    const { proposal } = this.state;
    if (!proposal) return;
    const chosen = proposal.changes.filter(({ id }) => ids.includes(id));
    if (!chosen.length) return this.discard();
    this.leftOut.push(
      ...proposal.changes
        .filter((one) => !chosen.includes(one))
        .map((one) => noted(one, proposal.before)),
    );
    const { length } = this.state.rounds;
    try {
      await this.carryOut(chosen, signal);
    } finally {
      // When nothing could be done, the proposal stays there to be applied again.
      if (this.state.rounds.length > length) this.settled();
    }
    if (this.hasMore(true)) await this.goOn(signal);
    else this.set({ phase: 'done' });
  }

  /** The deck as it was when the request was sent. */
  get deck(): PresentationSnapshot | undefined {
    return this.read?.snapshot;
  }

  /** What the deck builder starts from: the request, and the open presentation as a source. */
  get task(): { brief: string; count: number; source?: Material } | undefined {
    const { builder } = this.state;
    if (!builder) return undefined;
    const source = this.read && asMaterial(this.read);
    return {
      brief: taskOf(this.options.words, builder.brief),
      count: builder.pages,
      ...(source && { source }),
    };
  }

  /** The selected objects this is about, when it is about them only. */
  get only(): string[] | undefined {
    return this.selection?.shapeIds;
  }

  /** Makes what is still to come without asking. */
  dontAsk() {
    this.options.automatic = true;
  }

  /** Nothing waits for the person any more. */
  private settled(next?: Partial<TurnState>) {
    this.offered = undefined;
    this.set({
      proposal: undefined,
      fewer: undefined,
      gone: undefined,
      doubt: undefined,
      unsure: undefined,
      ...next,
    });
  }
  /** Lets a proposal go. A later request may come back to it. */
  discard() {
    const { offered } = this;
    this.settled({ phase: 'done', discarded: true });
    this.offered = offered;
  }

  /** Takes back all that this request changed. */
  async undo(): Promise<void> {
    const back = (this.back ??= {
      steps: [...this.state.rounds].reverse().flatMap(({ applied }) => applied.undo),
      left: 0,
    });
    // One by one: after a step that fails, the next try goes on with it.
    while (back.steps.length) {
      const [step] = back.steps;
      back.left += (await this.options.editor.undo([step])).left;
      back.steps.shift();
    }
    // What was still proposed was about the deck with those changes.
    this.settled({ phase: 'done', undone: { left: back.left } });
  }

  /** This request as later ones know it. */
  past(): PastTurn {
    const { say, rounds, undone, builder, phase } = this.state;
    return {
      words: this.options.words,
      say,
      done: [
        ...rounds.flatMap(({ changes, before }) => changes.map((change) => noted(change, before))),
        ...this.leftOut.map(leftOut),
        ...(builder ? [`a deck of ${builder.pages} slides went to the deck builder`] : []),
      ],
      ...(this.offered && { proposed: this.offered }),
      ...(!undone && { slides: [...this.edited, ...this.made, ...this.copies] }),
      ...(this.more && !undone && { left: this.more }),
      ...(phase !== 'done' && phase !== 'waiting' && { stopped: true }),
      ...(undone && { undone: true }),
    };
  }
}

const leftOut = (change: string) => `left out by the person: ${change}`;
/** What is seen on a slide, for the model, and what helps. */
const told = (issue: Issue, deck: PresentationSnapshot) =>
  tellIssue(issue, deck).model.replace(/#TrioBridge \w+/g, 'the new text') +
  (issue.kind === 'overlap' ? '; the op arrange works out places that don’t overlap' : '');
/** Figures without a source, for the model and for the person. */
const noSource = (figures: string[]) =>
  `These figures are in none of the slides, files and messages: ${figures.join(', ')}. Take them out or use the right ones, unless you worked them out from others.`;
function pleaseCheck(figures: string[]): string {
  const [some, more] = [figures.slice(0, 5).join(t('、', ', ')), figures.length - 5];
  return t(
    `请核对：${some}${more > 0 ? ` 等 ${figures.length} 个数字` : ''} 在演示稿、资料和对话里都找不到。`,
    `Please check: ${some}${more > 0 ? ` and ${more} more` : ''} ${figures.length > 1 ? 'are' : 'is'} in none of the slides, files and messages.`,
  );
}
const secondsSince = (started: number) => Math.max(1, Math.round((Date.now() - started) / 1000));
const operationsOf = ({ changes }: Answer): unknown[] => (Array.isArray(changes) ? changes : []);
/** Whether an answer meant to change something. */
const asksForChanges = ({ changes, broken }: Answer) =>
  broken.length > 0 || (Array.isArray(changes) && changes.length > 0);
const objectOf = ({ slideId, shapeId }: ShapePatch) => `${slideId}/${shapeId}`;
const undoes = (changes: DeckChange[]) => changes.some(({ kind }) => kind === 'undo');
/** Changes to what is on a slide. */
const EDITS: DeckChange['kind'][] = ['edit', 'background'];
/** The operations that can put a slide right. */
const REPAIRS = ['set', 'style', 'replace', 'arrange', 'rebuild', 'background'];
/** The slides that are there already which a change is about. */
const slidesOf = (change: DeckChange): string[] => {
  switch (change.kind) {
    case 'edit':
      return [change.patch.slideId];
    case 'background':
    case 'copy':
    case 'erase':
      return [change.slideId];
    case 'text':
      return change.boxes.map(({ slideId }) => slideId);
    case 'add':
    case 'undo':
      return [];
    default:
      return change.slideIds;
  }
};
/** The slides whose objects are changed or get company, not made anew. */
const edited = (changes: DeckChange[]): string[] => [
  ...new Set(
    changes.flatMap((one) =>
      one.kind === 'edit' || one.kind === 'background' || one.kind === 'text' ? slidesOf(one) : [],
    ),
  ),
];
function check(signal: AbortSignal) {
  if (signal.aborted) throw new DOMException('Stopped', 'AbortError');
}
