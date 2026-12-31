// One request about a document, from reading it to a look at the result.
import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { asksNothing, mayGoBack, undoAsked, undoesMore } from '../../core/intent';
import { ModelError } from '../../core/model-client';
import type { ChatMessage, CompletionPurpose } from '../../core/types';
import { aligned } from '../../document/align';
import { OTHER_DOCUMENT } from '../../document/messages';
import type { DocumentAccess, Step as DocumentStep } from '../../document/types';
import type { MaterialContext } from '../../presentation/types';
import { readGiven, type GivenAnswer } from '../shared/answer';
import {
  correction,
  misread,
  TOO_LONG,
  type PastTurn,
  type Progress,
  tooLateToUndo,
} from '../shared/conversation';
import { check, secondsSince } from '../shared/time';
import { ASKS, DONE } from '../shared/words';
import {
  accept,
  applyChanges,
  numbersSince,
  takeBack,
  type Lost,
  type Round as Made,
} from './apply';
import {
  resolveChanges,
  type DocAbilities,
  type DocChange,
  type Only,
  type Resolved,
} from './changes';
import { asksForChanges, claims, foreseen, operationsOf, type Problem, type Why } from './checks';
import { fieldsOf } from './desk';
import { placesOf as numbersAsPlaces, stretchListing, type Listing } from './map';
import { noted, placesOf } from './noted';
import { docMessages } from './prompt';
import { isWithin, readDocument, selectedIn, type DocRead, type Stretch } from './read';
import { regionAfter, regionIn } from './region';
import { review, tellIssue, type Issue } from './review';
import { overlooked } from './slips';
import {
  ABOUT_FORM,
  localDay,
  OTHER_PARTS,
  plainly,
  TO_DO,
  TRACKED,
  WILL,
  withPlaces,
  wordsIn,
} from './said';
import { Wanted } from './wanted';
import { changeText, noteText, notMade, whatStays, whyNot } from './wording';

/**
 * How often the model is asked at most for one request, or for each part of a long document, and
 * how many parts that may have.
 */
const MOST_ROUNDS = 12;
const MOST_PARTS = 40;
/** How often it may ask to see something before it answers. */
const MOST_LOOKS = 5;
/** How often an answer goes back to be corrected before what can be made of it is made. */
const MOST_CORRECTIONS = 2;
/** How often the result is put right after a look at it. */
const MOST_REPAIRS = 2;
/** How often the model may promise more without a change. */
/** What puts something right that is there. */
const MENDS = [
  'edit',
  'rewrite',
  'replace',
  'tidy',
  'renumber',
  'style',
  'format',
  'list',
  'cells',
];
const MOST_PROMISES = 2;
/** As much as goes to the model when it asks to see something. */
const MOST_SHOWN = 24_000;
/** As much of what was proposed as goes along for later requests, and as many of the changes. */
const MOST_OFFERED = 6000;
const MOST_TOLD = 24;

/** Changes the person decides on. */
export interface Proposal {
  changes: DocChange[];
  /** Those that aren't ticked, by ID. */
  left?: string[];
}
/** Changes that were made in one go. */
export interface Round {
  changes: DocChange[];
  made: Made[];
}
/** Why changes wait for the person, in Auto-edit too. */
export type Asks =
  /** The request is a question. */
  | { kind: 'question' }
  /** Text would go that nobody asked to take away. */
  | { kind: 'gone' }
  /** Figures of the new text are from nowhere. */
  | { kind: 'unknown'; figures: string[] }
  /** Tracked changes of others would be accepted or rejected, which can't be taken back. */
  | { kind: 'settled'; count: number }
  /** The new text is in another language than the document. */
  | { kind: 'language' };

/** A step of the thought process: what was read, looked up, thought, checked and made. */
export type Step =
  | { kind: 'read'; paragraphs: number; words: number; selected?: Stretch; only?: boolean }
  /** A part of a long document. */
  | { kind: 'part'; part: number; parts: number }
  | { kind: 'looked'; count: number }
  /** What the model keeps in mind of a part. */
  | { kind: 'noted'; text: string }
  /** What the model says of how it decides, and how long it took. */
  | { kind: 'thought'; text: string; seconds: number }
  /** Its changes went back to it, and why. */
  | { kind: 'returned'; why: Why[]; figures?: string[] }
  /** Its answer couldn't be read. */
  | { kind: 'misread' }
  /** Changes were made, and so many things don't look right after them. */
  | { kind: 'made'; changes: number; issues: number }
  /** What earlier requests changed was taken back. */
  | { kind: 'undone'; requests: number };

export interface TurnState {
  phase: 'reading' | 'thinking' | 'looking' | 'changing' | 'checking' | 'waiting' | 'done';
  /** While changing: how many of the changes are made. */
  progress?: { done: number; all: number };
  /** While a long document is gone through. */
  part?: { part: number; parts: number };
  /** What was read. */
  document?: { paragraphs: number; words: number; selected?: Stretch; only?: boolean };
  steps: Step[];
  /** The model's words: the latest, and those of the parts before it. */
  say: string;
  earlier: string[];
  rounds: Round[];
  proposal?: Proposal;
  asks?: Asks;
  /** What doesn't look right after the changes. */
  issues: Issue[];
  /** Changes the model asked for that weren't made, and the like, in words. */
  omitted: (() => string)[];
  /** The person turned the changes down. */
  discarded?: boolean;
  /** The tracked changes were taken over. */
  accepted?: boolean;
  /** The changes were taken back, but for those the person went on with. */
  undone?: { left: number; stays: Lost[] };
}
export interface TurnOptions {
  words: string;
  /** Changes are made without asking. */
  automatic: boolean;
  /** Changes are written as tracked changes. */
  track: boolean;
  turns: PastTurn[];
  /** The same turns, to take back what they changed. */
  earlier?: DocTurn[];
  access: DocumentAccess;
  context: MaterialContext;
  /** Nothing but the selected text may be seen and changed. */
  onlySelected?: boolean;
  /** Today, such as 2026-12-30. */
  today?: string;
  /** How much of a document is shown at once. */
  room?: number;
  request: (
    messages: ChatMessage[],
    signal: AbortSignal,
    purpose?: CompletionPurpose,
  ) => Promise<string>;
  onChange: (state: TurnState) => void;
}

/** An answer, what is to be done after it, and what is wrong with that. */
interface Attempt {
  answer: GivenAnswer;
  operations: unknown[];
  resolved: Resolved;
  problems: Problem[];
}
/** What is wrong with a part of an answer only: the rest of it is right as it is. */
const PARTIAL: Why[] = ['cannot', 'beyond', 'elsewhere', 'lost', 'misfit', 'unknown'];
/** Operations that are about the whole document at once, however much of it is shown. */
const EVERYWHERE = ['replace', 'tidy', 'renumber', 'undo', 'settle'];
const nameOf = (operation: unknown) => String(fieldsOf(operation).op ?? '');
/** What an operation is about, to tell whether another one is meant to take its place. */
const targetOf = (operation: unknown) => {
  const { op, p, find, after, before, at, section, table, comment } = fieldsOf(operation);
  return JSON.stringify([op, p, find, after, before, at, section, table, comment]);
};
/**
 * The operations of an answer with what was right in the one before, which had to be corrected in
 * a part. A model often gives that part only, though it is asked for all.
 */
function completed(next: unknown[], before?: Attempt): unknown[] {
  if (!before || !next.length) return next;
  const { problems, resolved, operations } = before;
  if (problems.some(({ why }) => !PARTIAL.includes(why))) return next;
  const wrong = new Set(problems.flatMap(({ about = [] }) => about));
  const again = new Set(next.map(targetOf));
  const kept = [...new Set(resolved.changes.map(({ op }) => op))]
    .filter((op) => !wrong.has(op))
    .map((op) => operations[op])
    .filter((one) => !again.has(targetOf(one)));
  return kept.length && next.length < operations.length ? [...kept, ...next] : next;
}

const SHOWN =
  'What you asked for is there now, under YOU ASKED TO SEE. Go on from it, and answer with the whole JSON.';
const leftOut = (change: string) => `left out by the person: ${change}`;
/** Where a paragraph is by now, or what comes after the last one before it that is still there. */
function placeNow(at: number, numbers: Map<number, number>): number {
  for (let own = at; own > 0; own--) {
    const now = numbers.get(own);
    if (now) return own === at ? now : now + 1;
  }
  return 1;
}

/**
 * One request of the conversation. It asks the model as often as the task needs, and shows what it
 * does through `onChange`.
 */
export class DocTurn {
  state: TurnState = {
    ...{ phase: 'reading', steps: [], say: '', earlier: [], rounds: [], issues: [], omitted: [] },
  };
  private readonly options: TurnOptions;
  /** The document when the request was sent, and as it is now. */
  private first?: DocRead;
  private read?: DocRead;
  /** What the model was shown when it answered last, and when it said something. */
  private answered?: DocRead;
  private readonly spoken = new Map<string, DocRead>();
  private asked = 0;
  private looks = 0;
  private corrections = 0;
  private repairs = 0;
  private promises = 0;
  private toldQuestion = false;
  /** What it was asked about already: the second answer counts. */
  private readonly askedAbout = new Set<Why>();
  /** Of answers that went back, the best so far. */
  private best?: Attempt;
  /** The answer that went back last. */
  private returned?: string;
  /** What the model thought first of this step, and what it said about the document. */
  private thought = '';
  private said = '';
  /** What it asked to see, answered, and what it was. */
  private looked?: string;
  private readonly shown = new Set<string>();
  /** An answer that went back, and why. It is over once something is applied. */
  private extra: ChatMessage[] = [];
  /** What is seen to be wrong after the changes, for the model to put right. */
  private problems: string[] = [];
  private repairing = false;
  /** Operations that were carried out, or are about to be, and how many changes they made. */
  private readonly carried = new Set<string>();
  private operations: unknown[] = [];
  private count = 0;
  private readonly leftOut: string[] = [];
  /** How many changes couldn't be made, or were about something else than what is selected. */
  private impossible = 0;
  private outside = 0;
  /** What was proposed, for later requests. */
  private offered?: string;
  /** The tracked changes that are there, in words, where the request is about them. */
  private trackedThere?: string;
  private more?: string;
  /** The words that may change, when only some are meant. */
  private region?: Only;
  /** Of a long document: the part that is shown, where it begins and where the next one does. */
  private part = 1;
  private from?: number;
  private next?: number;
  private listing?: Listing;
  /** The next part is to follow when this one is done. */
  private onward = false;
  /** What the model noted of the parts before, and what is to be changed in them. */
  private readonly notes: string[] = [];
  private gathered: unknown[] = [];

  constructor(options: TurnOptions) {
    this.options = options;
  }

  private set(next: Partial<TurnState>) {
    this.state = { ...this.state, ...next };
    this.options.onChange(this.state);
  }
  private step(step: Step) {
    this.set({ steps: [...this.state.steps, step] });
  }
  /** Tells the person something, once. */
  private note(...notes: (() => string)[]) {
    const { omitted } = this.state;
    const said = new Set(omitted.map((note) => note()));
    this.set({ omitted: [...omitted, ...notes.filter((note) => !said.has(note()))] });
  }
  /** Says something. What was said before stays when something came of it. */
  private speak(say: string) {
    const { say: before, earlier, rounds } = this.state;
    if (!say || say === before) return;
    this.spoken.set(say, this.answered ?? this.read!);
    const stays = before && (rounds.length > 0 || this.gathered.length > 0);
    this.set({ say, ...(stays && { earlier: [...earlier, before] }) });
  }

  /** The document as it is now. It has to be the same one as before. */
  private async look(): Promise<DocRead> {
    const read = await readDocument(this.options.access);
    if (this.read && this.read.info.id !== read.info.id) throw new Error(uiMessage(OTHER_DOCUMENT));
    return read;
  }

  /**
   * Reads the document and does what is asked, or proposes it. It rejects when it is stopped or
   * something fails. Run again, it goes on from what is done.
   */
  async run(signal: AbortSignal): Promise<void> {
    const { words } = this.options;
    if (asksNothing(words)) {
      // Nothing is asked for. A model finds something to do all the same.
      const say = t(
        '不客气。还要改什么，接着说就行。',
        'You’re welcome. Just say what to change next.',
      );
      return this.set({ phase: 'done', say });
    }
    const tooLate = !this.takeable.length && tooLateToUndo(words, this.options.turns, 'document');
    if (tooLate) return this.set({ phase: 'done', say: tooLate });
    this.set({ phase: 'reading' });
    const read = await this.look();
    check(signal);
    this.start(read);
    this.tellRead();
    // Nothing but Undo in words: that is what the button does, too.
    const back = undoAsked(words);
    const { takeable } = this;
    if (back && takeable.length && !this.state.rounds.length) {
      await this.takeBackEarlier(Math.min(back, takeable.length));
      return this.set({ phase: 'done' });
    }
    await this.goOn(signal);
  }
  /** Begins with the document as it was read, or goes on with it. */
  private start(read: DocRead) {
    const { read: before, region } = this;
    this.extra = [];
    this.repairing = false;
    if (before && this.first) {
      // Changes that wait are about the document as it was. It is read again before they are made.
      if (this.gathered.length) return;
      const { numbers } = numbersSince(before, read);
      if (this.from) this.from = placeNow(this.from, numbers);
      this.region = region && regionIn(region, numbers, read.info.paragraphs);
      this.read = read;
      if (this.region || !region || !this.options.onlySelected) return;
    }
    this.first ??= read;
    this.read = read;
    this.region = this.regionOf(read);
  }
  /** What may be changed: the selected words, unless the request speaks of others or of all. */
  private regionOf({ info }: DocRead): Only | undefined {
    const { onlySelected } = this.options;
    const isSelected = selectedIn(info) !== undefined;
    if (onlySelected && !isSelected)
      throw new Error(
        t(
          '没有选中文字。请先选中，或取消“只看选中的文字”。',
          'Nothing is selected. Select some text, or turn off “Selected text only”.',
        ),
      );
    const { isElsewhere, question } = this.wants;
    return isSelected && (onlySelected || (!isElsewhere && !question)) ? info.selected : undefined;
  }
  /** Tells what was read. */
  private tellRead() {
    const { info } = this.read!;
    const texts = info.paragraphs.map(({ text }) => text);
    const only = this.options.onlySelected ? this.region : undefined;
    const own = only
      ? texts
          .slice(only.from.at - 1, only.to.at)
          .map((text, i, all) =>
            text.slice(i ? 0 : only.from.offset, i < all.length - 1 ? undefined : only.to.offset),
          )
      : texts;
    const selected = selectedIn(info);
    const document = {
      paragraphs: own.filter((text) => text.trim()).length,
      words: wordsIn(own),
      ...(selected && { selected }),
      ...(only && { only: true }),
    };
    this.set({ document });
    this.step({ kind: 'read', ...document });
  }

  private async goOn(signal: AbortSignal): Promise<void> {
    while (this.asked < MOST_ROUNDS) {
      const answer = await this.ask(signal);
      const { question, needsAll, goesThrough } = this.wants;
      const given = operationsOf(answer);
      // What was carried out isn't done once more when a model gives its whole answer again.
      let operations = given.filter((one) => !this.carried.has(JSON.stringify(one)));
      if (given.length && !operations.length && !answer.broken.length && !answer.read.length) {
        this.onward ||= this.wantsNext(answer, given);
        this.more = undefined;
        if (this.moveOn()) continue;
        break;
      }
      const wanted = answer.read.filter((one) => !this.shown.has(JSON.stringify(one)));
      const { onlySelected } = this.options;
      if (wanted.length && !operations.length && this.looks < MOST_LOOKS && !onlySelected) {
        this.lookFor(wanted);
        this.goOnFrom(answer);
        continue;
      }
      if (
        this.next !== undefined &&
        (needsAll || (answer.next && !given.length && !goesThrough && answer.say))
      ) {
        // What it needs of this part is noted. What is asked comes with the last one.
        const text = answer.say || answer.think;
        this.notes.push(text);
        this.step({ kind: 'noted', text });
        this.onward = true;
        this.moveOn();
        continue;
      }
      if (answer.read.length && !operations.length && !answer.say && this.firstTime('empty')) {
        const text = 'You have been shown all there is to what you ask for. Answer now.';
        this.sendBack(answer, [{ why: 'empty', text }]);
        continue;
      }
      operations = completed(operations, this.best);
      let resolved = this.resolve(operations, answer);
      if (this.wants.proof && !question && resolved.changes.length) {
        const { listing, scope } = this;
        const slips = overlooked(
          resolved,
          (at) => isWithin(at, listing!.shown) && (!scope || isWithin(at, scope)),
        );
        if (slips) {
          operations = [...operations, slips];
          resolved = this.resolve(operations, answer);
        }
      }
      resolved.refused.push(...answer.broken);
      const back = resolved.changes.find(({ kind }) => kind === 'undo');
      if (back?.kind === 'undo') {
        if (!undoesMore(this.options.words)) back.requests = 1;
        // The rest is about paragraphs as they are once that is taken back.
        if (resolved.changes.length + resolved.refused.length > 1)
          answer.more ??= 'the rest of the request';
        Object.assign(resolved, { changes: [back], refused: [], beyond: [] });
      }
      if (this.repairing) {
        // Only what is seen to be wrong counts, and a look at the result follows anyway.
        const mends = ({ op }: DocChange) => MENDS.includes(nameOf(operations[op]));
        const all = operations.map((one) => (MENDS.includes(nameOf(one)) ? one : undefined));
        if (!resolved.changes.every(mends)) Object.assign(resolved, this.resolve(all, answer));
        Object.assign(resolved, { refused: [], beyond: [] });
        answer.more = undefined;
      }
      const problems = this.repairing
        ? []
        : foreseen(
            {
              wants: this.wants,
              isMade: this.state.rounds.length > 0 || this.gathered.length > 0,
              hasNext: this.next !== undefined,
              shown: this.listing!.shown,
              ...(this.region && { within: { from: this.region.from.at, to: this.region.to.at } }),
              firstTime: (about) => this.firstTime(about),
            },
            resolved,
            answer,
          );
      let take: Attempt = { answer, operations, resolved, problems };
      if (question) {
        const outcome = this.answerQuestion(take);
        if (outcome === 'waits') return;
        if (outcome === 'again') continue;
        break;
      }
      // Word for word the same again: asking once more brings nothing else.
      const stuck = answer.raw === this.returned;
      if (this.best && this.isWorse(take, this.best)) take = this.best;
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
      this.onward ||= this.wantsNext(take.answer, take.operations);
      // In Ask first the changes of this part wait for those of the others.
      if (!this.options.automatic && this.onward && this.next !== undefined) {
        const made = new Set(take.resolved.changes.map(({ op }) => op));
        this.tell(take);
        this.speak(take.answer.say);
        this.gathered.push(...take.operations.filter((_, op) => made.has(op)));
        this.moveOn();
        continue;
      }
      if (await this.settle(take, signal)) return;
      const done = take.resolved.changes.length > 0;
      this.promises = done ? 0 : this.promises + 1;
      if (this.promises <= MOST_PROMISES && this.hasMore(done)) continue;
      this.more = undefined;
      if (!this.moveOn()) break;
    }
    if (this.more || (this.onward && this.next !== undefined)) this.note(noteText.unfinished);
    this.set({ phase: 'done', progress: undefined, part: undefined });
  }

  /** Whether the next part of a long document is to be gone through as well. */
  private wantsNext({ next, more = '' }: GivenAnswer, operations: unknown[]): boolean {
    if (this.next === undefined) return false;
    const isDone =
      operations.length > 0 && operations.every((one) => EVERYWHERE.includes(nameOf(one)));
    return next === true || OTHER_PARTS.test(more) || (this.wants.goesThrough && !isDone);
  }
  /** Goes on with the next part, if there is one and it is wanted. */
  private moveOn(): boolean {
    if (!this.onward || this.next === undefined || this.part >= MOST_PARTS) return false;
    // After what was changed in this one.
    const { numbers } = aligned(this.answered!.info.paragraphs, this.read!.info.paragraphs);
    this.from = placeNow(this.next, numbers);
    this.part++;
    // Each part is a task of its own.
    [this.asked, this.looks, this.corrections, this.repairs, this.promises] = [0, 0, 0, 0, 0];
    [this.extra, this.problems, this.best, this.more] = [[], [], undefined, undefined];
    [this.onward, this.repairing, this.thought, this.said] = [false, false, '', ''];
    this.looked = undefined;
    this.shown.clear();
    this.askedAbout.clear();
    return true;
  }

  /** Tells the person what the model says. What it would change waits for a click. */
  private answerQuestion(take: Attempt): 'again' | 'waits' | 'answered' {
    const { answer, resolved } = take;
    const announces = asksForChanges(answer) && (WILL.test(answer.say) || DONE.test(answer.say));
    if (announces && !this.toldQuestion) {
      this.toldQuestion = true;
      const text =
        'This is a question, and say only tells what you do. Answer it there, from the text, and leave changes empty.';
      this.sendBack(answer, [{ why: 'question', text }]);
      return 'again';
    }
    const unknown = this.wants.unfounded(answer.say);
    if (unknown.length && this.firstTime('unknown')) {
      const text = `These figures are nowhere in the document, the files or the conversation: ${unknown.join(', ')}. Leave them out, or say where they are from.`;
      this.sendBack(answer, [{ why: 'unknown', text, figures: unknown }]);
      return 'again';
    }
    this.speak(answer.say);
    if (unknown.length) this.note(() => noteText.unknown(unknown));
    const { changes } = resolved;
    if (changes.length && !take.problems.some(({ why }) => why === 'cannot')) {
      this.propose(take, changes, { kind: 'question' });
      return 'waits';
    }
    if (claims(answer)) this.note(noteText.onlyAnswered);
    return 'answered';
  }

  /** Whether an answer is worse than another: more of it can't be made, or nothing is left of it. */
  private isWorse(one: Attempt, other: Attempt): boolean {
    const [a, b] = [one, other].map(({ resolved }) => resolved);
    // To leave everything as it is does less harm than to take away what nobody wants to go.
    const harm = ({ problems }: Attempt) =>
      problems.some(({ why }) => why === 'gone' || why === 'language');
    if (harm(one) !== harm(other)) return harm(one);
    if (!a.changes.length && b.changes.length) return true;
    const refused = (own: Resolved) => own.refused.length + own.beyond.length;
    if (a.changes.length && !b.changes.length) return false;
    if (refused(a) !== refused(b)) return refused(a) > refused(b);
    return one.problems.length > other.problems.length;
  }

  /** Works operations out, in a later read with the numbers that paragraphs have there. */
  private resolve(
    operations: unknown[],
    answer?: GivenAnswer,
    read = this.read!,
    numbers?: Map<number, number>,
  ): Resolved {
    const { region, tracks: track } = this;
    // More is meant than what is selected, unless nothing else may be seen.
    const isFree = !region || (answer?.beyond && !this.options.onlySelected);
    const nowhere: Only = { from: { at: 0, offset: 0 }, to: { at: 0, offset: 0 } };
    const only = isFree
      ? undefined
      : numbers
        ? (regionIn(region, numbers, read.info.paragraphs) ?? nowhere)
        : region;
    return resolveChanges(operations, read, {
      ...{ can: this.abilities, track },
      ...(only && { only }),
      ...(numbers && { numbers }),
    });
  }
  /** Whether what is written is tracked: also where Word does that by itself. */
  private get tracks(): boolean {
    return this.options.track || this.read?.info.tracking === true;
  }

  /** Shows the model what it asked to see. */
  private lookFor(wanted: unknown[]) {
    this.set({ phase: 'looking' });
    this.looks++;
    const { paragraphs } = this.read!.info;
    let room = MOST_SHOWN;
    const answers = wanted.map((one) => {
      this.shown.add(JSON.stringify(one));
      const { find } = fieldsOf(one);
      let stretches: Stretch[];
      let head = '';
      if (find !== undefined) {
        const own = String(find).toLowerCase();
        const at = paragraphs.flatMap(({ text }, i) =>
          text.toLowerCase().includes(own) ? [i + 1] : [],
        );
        head = `“${String(find)}”: ${at.length ? numbersAsPlaces(at, 60) : 'nowhere'}\n`;
        stretches = at.map((from) => ({ from, to: from }));
      } else {
        const [from, to = from] = (String(one).match(/\d+/g) ?? []).map(Number);
        stretches = from ? [{ from, to }] : [];
      }
      const text = head + stretchListing(this.read!, stretches);
      const shown = text.length > room ? `${text.slice(0, Math.max(0, room))}… (cut off)` : text;
      room -= shown.length;
      return shown;
    });
    this.looked = [this.looked, ...answers].filter(Boolean).join('\n\n');
    this.step({ kind: 'looked', count: wanted.length });
  }
  /** The model has what it asked to see. What it had to put right comes after that. */
  private goOnFrom({ raw }: GivenAnswer) {
    if (this.extra.length)
      this.extra = [
        ...this.extra,
        { role: 'assistant', content: raw },
        { role: 'user', content: SHOWN },
      ];
  }
  /** An answer goes back to the model with what is wrong with it. */
  private sendBack(answer: GivenAnswer, problems: Problem[]) {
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
  private firstTime(about: Why): boolean {
    const { size } = this.askedAbout;
    return this.askedAbout.add(about).size > size;
  }

  /** The part of the document that the request is about, by the numbers that are there now. */
  private get scope(): Stretch | undefined {
    const { region, first, read, wants } = this;
    if (region) return { from: region.from.at, to: region.to.at };
    if (!wants.scope) return undefined;
    const behind = first!.info.paragraphs.length - wants.scope.to;
    return { from: wants.scope.from, to: read!.info.paragraphs.length - behind };
  }

  private async ask(signal: AbortSignal): Promise<GivenAnswer> {
    const { words, context, automatic, turns, request, room, onlySelected } = this.options;
    if (this.wants.aboutTracked && !onlySelected)
      this.trackedThere = await trackedIn(this.options.access, this.read!);
    for (let misses = 0; ; misses++) {
      check(signal);
      this.set({ phase: 'thinking', progress: undefined });
      this.asked++;
      const { region, scope } = this;
      const { question, needsAll, goesThrough, aboutForm, noticing, follows } = this.wants;
      const read = this.read!;
      const { messages, listing } = docMessages({
        ...{ words, context, automatic, turns, read, track: this.tracks },
        ...{ question, needsAll, goesThrough, aboutForm },
        ...(noticing && { noticing }),
        ...(follows && !region && !this.state.rounds.length && { follows }),
        can: this.abilities,
        ...(this.trackedThere && { tracked: this.trackedThere }),
        progress: this.progress,
        noted: this.notes,
        ...(room && { room }),
        ...(this.from && { from: this.from, part: this.part }),
        ...(this.looked && { looked: this.looked }),
        ...(region && (onlySelected ? { only: region } : { within: region })),
        ...(scope && { scope }),
      });
      const { part, parts, next } = listing;
      if (parts > 1 && (this.listing?.part !== part || this.listing.parts === 1)) {
        this.set({ part: { part, parts } });
        this.step({ kind: 'part', part, parts });
      }
      [this.listing, this.answered, this.next] = [listing, read, next];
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
      const texts = read.info.paragraphs.map(({ text }) => text);
      const answer = readGiven(raw, {
        plainly: (text) => withPlaces(plainly(text), words, texts),
      });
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

  /** Does what an answer says and tells the person, or proposes it, and then waits. */
  private async settle(take: Attempt, signal: AbortSignal): Promise<boolean> {
    const { answer } = take;
    let { operations, resolved } = take;
    if (this.gathered.length) {
      // The changes of all parts together, worked out on the whole document.
      operations = [...this.gathered, ...operations];
      const { refused, beyond } = resolved;
      resolved = { ...this.resolve(operations, answer), refused, beyond };
    }
    const { changes, refused, beyond } = resolved;
    // How an answer was put right is nothing for the person: what it said before is.
    const say = (ABOUT_FORM.test(answer.say) && this.said) || answer.say;
    this.extra = [];
    this.thought = this.said = '';
    this.corrections = 0;
    this.best = undefined;
    const goesOn = this.onward && this.next !== undefined;
    // What the person has to say first is no work that is left, nor is a remark on what was done.
    const { more = '' } = answer;
    const nothing = !changes.length && !this.state.rounds.length && !goesOn;
    const asksPerson = (nothing && ASKS.test(answer.say)) || ASKS.test(more);
    const isRemark = DONE.test(more) && !TO_DO.test(more);
    const isPart = goesOn && OTHER_PARTS.test(more);
    this.more = asksPerson || isRemark || isPart ? undefined : answer.more;
    const failed =
      nothing &&
      !this.more &&
      (refused.length > 0 || beyond.length > 0 || (!resolved.same && claims(answer)));
    if (!this.repairing) this.speak(failed ? noteText.unchanged() : say);
    this.gathered = [];
    if (answer.beyond && !this.options.onlySelected) this.region = undefined;
    const asks = this.asksFirst(resolved);
    this.tell(
      { ...take, resolved },
      {
        nothing: nothing && !this.more && (failed || asksForChanges(answer)),
        claimed: claims(answer),
        asked: asks?.kind === 'unknown',
      },
    );
    if (!changes.length) return false;
    this.operations = operations;
    this.count = changes.length;
    if (!this.options.automatic || asks) {
      this.propose({ ...take, operations }, changes, asks);
      return true;
    }
    try {
      await this.carryOut(changes, signal);
    } catch (error) {
      // What it says was done isn't.
      if (!this.state.rounds.length) this.set({ say: '' });
      throw error;
    }
    return false;
  }
  /** Why changes wait for a click, whatever the mode is. */
  private asksFirst(resolved: Resolved): Asks | undefined {
    const { changes } = resolved;
    const settled = changes.flatMap((one) => (one.kind === 'settle' ? [one.count] : []));
    if (settled.length && !TRACKED.test(this.options.words))
      return { kind: 'settled', count: settled.reduce((sum, one) => sum + one, 0) };
    if (this.repairing) return undefined;
    const { wants } = this;
    if (wants.inAnotherLanguage(changes).length) return { kind: 'language' };
    if (wants.unasked(changes, resolved).length) return { kind: 'gone' };
    const figures = wants.fromNowhere(changes);
    return figures.length && this.options.automatic ? { kind: 'unknown', figures } : undefined;
  }

  /** Changes wait for the person, and why they do. */
  private propose({ operations }: Attempt, changes: DocChange[], asks?: Asks) {
    this.operations = operations;
    this.count = changes.length;
    // “Yes, but shorter” is made of the same operations.
    const all = JSON.stringify(operations);
    this.offered = all.length > MOST_OFFERED ? told(changes.map(noted)).join('; ') : all;
    this.set({ phase: 'waiting', asks, proposal: { changes }, part: undefined });
  }

  /** Tells the person what became of changes the model asked for, where it isn't as they read. */
  private tell(
    { resolved }: Pick<Attempt, 'resolved'>,
    { nothing = false, claimed = false, asked = false } = {},
  ) {
    const { changes, refused, beyond } = resolved;
    const notes: (() => string)[] = [];
    this.outside += beyond.length;
    this.impossible += refused.length;
    if (beyond.length) notes.push(() => noteText.outside(this.outside));
    if (refused.length)
      notes.push(nothing ? noteText.impossible : () => noteText.leftOut(this.impossible));
    else if (nothing && !beyond.length) notes.push(claimed ? noteText.claimed : noteText.same);
    const { wants } = this;
    const unknown = asked ? [] : wants.fromNowhere(changes);
    if (unknown.length) notes.push(() => noteText.unknown(unknown));
    const lost = wants.lostFigures(changes).flatMap(({ figures }) => figures);
    if (lost.length) notes.push(() => noteText.lost(lost));
    if (wants.aboutItself(changes).length) notes.push(noteText.remark);
    if (notes.length) this.note(...notes);
  }

  /** The request, to hold changes against. */
  private get wants(): Wanted {
    const { words, turns, context, today = localDay() } = this.options;
    const { read, first = read, trackedThere } = this;
    const looked = [this.looked, trackedThere].filter(Boolean).join('\n');
    return new Wanted({
      ...{ words, turns, context, today, noted: this.notes, read: first!, now: read! },
      ...(looked && { looked }),
    });
  }

  /** Whether to ask again. */
  private hasMore(changed: boolean): boolean {
    this.problems = changed ? this.state.issues.map(tellIssue) : [];
    const repair = this.problems.length > 0 && this.repairs < MOST_REPAIRS;
    this.repairing = repair && !this.more;
    if (this.repairing) this.repairs++;
    return Boolean(this.more) || repair;
  }
  /** What has become of the request so far, once there is something to say. */
  private get progress(): Progress | undefined {
    const done = [
      ...this.state.rounds.flatMap(({ changes }) => changes.map(noted)),
      ...this.leftOut.map(leftOut),
    ];
    const { more: next, problems } = this;
    return done.length || next || problems.length ? { done, next, problems } : undefined;
  }

  private get abilities(): DocAbilities {
    // A model that takes what it only proposed for done would take back what was there before.
    const { earlier = [], words } = this.options;
    const last = earlier[earlier.length - 1]?.state;
    const isOpen = last && !last.rounds.length && Boolean(last.proposal ?? last.discarded);
    return {
      undo: this.takeable.length > 0 && mayGoBack(words) && !isOpen,
      ...(this.read?.info.plainComments && { plainComments: true }),
    };
  }
  /** Earlier requests whose changes are still there, the latest first. */
  private get takeable(): DocTurn[] {
    return [...(this.options.earlier ?? [])].reverse().filter((turn) => turn.canUndo);
  }
  /** Whether what this request changed is still there and can be taken back. */
  get canUndo(): boolean {
    const { rounds, undone } = this.state;
    return !undone && rounds.some(({ made }) => made.length > 0);
  }
  /** Whether there are tracked changes of this request to be taken over. */
  get canAccept(): boolean {
    const { rounds, accepted } = this.state;
    return this.canUndo && !accepted && rounds.some(({ made }) => made.some(({ track }) => track));
  }
  private async takeBackEarlier(requests: number) {
    this.set({ phase: 'changing', progress: undefined });
    const turns = this.takeable.slice(0, requests);
    for (const turn of turns) await turn.undo();
    const { read: before, region } = this;
    this.read = this.first = await this.look();
    this.region =
      region &&
      regionIn(region, numbersSince(before!, this.read).numbers, this.read.info.paragraphs);
    const { length } = turns;
    // Given once more, it doesn’t take back what was before that.
    for (const one of this.operations)
      if (nameOf(one) === 'undo') this.carried.add(JSON.stringify(one));
    const change: DocChange = {
      ...{ id: 'u1', op: 0, kind: 'undo', requests: length, ids: [], steps: [] },
    };
    this.set({
      phase: 'checking',
      rounds: [...this.state.rounds, { changes: [change], made: [] }],
    });
    this.step({ kind: 'undone', requests: length });
    const all = turns.map(({ state }) => state.undone ?? { left: 0, stays: [] });
    const left = all.reduce((sum, one) => sum + one.left, 0);
    const stays = all.flatMap((one) => one.stays);
    // The model hasn't seen what came back, and it may say anything of it.
    if (!this.more) this.set({ say: left || stays.length ? '' : noteText.asBefore() });
    if (left || stays.length) this.note(() => whatStays({ left, stays }));
  }

  /** Makes changes on the document as it is now, and looks at the result. */
  private async carryOut(chosen: DocChange[], signal: AbortSignal) {
    const [back] = chosen.flatMap((one) => (one.kind === 'undo' ? [one] : []));
    if (back) return this.takeBackEarlier(back.requests);
    const { access } = this.options;
    // The person may have gone on working while the model thought.
    const read = await this.look();
    check(signal);
    const { numbers, same } = numbersSince(this.read!, read);
    this.set({ phase: 'changing', progress: { done: 0, all: chosen.length } });
    const wanted = new Set(chosen.map(({ op }) => op));
    /** Operations worked out once more: what some of them need may be gone, or left out. */
    const again = (some: Set<number>, now: DocRead, places?: Map<number, number>): DocChange[] => {
      const own = this.operations.map((one, i) => (some.has(i) ? one : undefined));
      const { changes, refused, beyond } = this.resolve(own, undefined, now, places);
      const lost = [
        ...refused.map((text) => ({ op: parseInt(text, 10) - 1, why: whyNot(text) })),
        ...beyond.map(({ op }) => ({ op, why: whyNot('') })),
      ];
      this.note(
        ...lost.flatMap(({ op, why }) => {
          const change = chosen.find((one) => one.op === op);
          return change ? [() => notMade(changeText(change), why)] : [];
        }),
      );
      return changes;
    };
    const all = chosen.length === this.count;
    const changes = same && all ? chosen : again(wanted, read, same ? undefined : numbers);
    // By the numbers of the read they are worked out on, whatever came in between.
    const own = new Map([...numbers].map(([first, last]) => [last, first]));
    const applied = await applyChanges(access, changes, read, {
      ...{ track: this.tracks, signal },
      progress: (done) => this.set({ progress: { done, all: chosen.length } }),
      again: (some, now, places) => {
        const since = new Map(
          [...places].flatMap(([last, at]) => {
            const first = same ? last : own.get(last);
            return first ? [[first, at] as [number, number]] : [];
          }),
        );
        return again(some, now, since);
      },
    });
    const { done, refused, rounds } = applied;
    const ids = new Set(done.map(({ op }) => op));
    this.operations.forEach((one, i) => {
      if (ids.has(i)) this.carried.add(JSON.stringify(one));
    });
    if (rounds.length)
      this.set({
        rounds: [
          ...this.state.rounds,
          { changes: rounds.flatMap((one) => one.changes), made: rounds },
        ],
      });
    this.note(
      ...refused.map(
        ({ change, why, halfway }) =>
          () =>
            notMade(changeText(change), uiMessage(why), halfway),
      ),
    );
    if (this.read!.info.id !== applied.read.info.id) throw new Error(uiMessage(OTHER_DOCUMENT));
    // What may change goes along with the text.
    const { region } = this;
    this.region = rounds.reduce<Only | undefined>(
      (one, round) => one && regionAfter(one, round),
      region && regionIn(region, numbers, read.info.paragraphs),
    );
    this.read = applied.read;
    // What was looked up may be different by now.
    this.shown.clear();
    this.looked = undefined;
    if (!done.length && refused.length) throw new Error(uiMessage(refused[0].why));
    this.set({ phase: 'checking', progress: undefined });
    const { wants, scope } = this;
    // What is still wrong counts once all of the document has been gone through.
    const isLast = this.next === undefined;
    const left = isLast ? wants.termsLeft(this.read.info.paragraphs) : [];
    const issues = review(rounds, this.first!, this.read, left, {
      ...(isLast && { slips: wants.proof, headings: wants.aboutHeadings }),
      ...(scope && { within: scope }),
    });
    this.set({ issues });
    if (rounds.length) this.step({ kind: 'made', changes: done.length, issues: issues.length });
    if (applied.stopped) check(signal);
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
    this.leftOut.push(...proposal.changes.filter((one) => !chosen.includes(one)).map(noted));
    const { length } = this.state.rounds;
    try {
      await this.carryOut(chosen, signal);
    } finally {
      // When nothing could be done, the proposal stays there to be applied again.
      if (this.state.rounds.length > length) this.settled();
    }
    if (this.hasMore(true) || this.moveOn()) await this.goOn(signal);
    else this.set({ phase: 'done' });
  }

  /** Makes what is still to come without asking. */
  dontAsk() {
    this.options.automatic = true;
  }
  /** Nothing waits for the person any more. */
  private settled(next?: Partial<TurnState>) {
    this.offered = undefined;
    this.set({ proposal: undefined, asks: undefined, ...next });
  }
  /** Lets a proposal go. A later request may come back to it. */
  discard() {
    const { offered } = this;
    if (this.onward && this.next !== undefined) this.more ??= 'the parts that come after';
    this.settled({ phase: 'done', discarded: true });
    this.offered = offered;
  }

  private get made(): Made[] {
    return this.state.rounds.flatMap((round) => round.made);
  }
  /** Takes back all that this request changed. */
  async undo(): Promise<void> {
    const undone = await inWords(takeBack(this.options.access, this.read!.info.id, this.made));
    // What was still proposed was about the document with those changes.
    this.settled({ phase: 'done', undone });
  }
  /** Takes over the tracked changes of this request. */
  async accept(): Promise<void> {
    await inWords(accept(this.options.access, this.read!.info.id, this.made));
    this.set({ accepted: true });
  }

  /** Shows paragraphs in Word that a text of the answer names, by the numbers it was given. */
  async show({ from, to }: Stretch, text = this.state.say): Promise<void> {
    const read = await this.look();
    const shown = this.spoken.get(text) ?? this.answered ?? this.read!;
    const { numbers } = aligned(shown.info.paragraphs, read.info.paragraphs);
    const [first, last] = [numbers.get(from), numbers.get(to)];
    const at = first ?? last;
    if (!at) throw new Error(noteText.gone());
    await this.select(at, last ?? at, read);
  }
  /** Shows where a change was made in a round, or where one that is proposed is to be. */
  async showChange(id: string, round?: number): Promise<void> {
    const { rounds, proposal } = this.state;
    const isIt = (one: DocChange) => one.id === id;
    const made =
      round === undefined ? undefined : rounds[round].made.find((one) => one.changes.some(isIt));
    const change = (made?.changes ?? proposal?.changes)?.find(isIt);
    if (!change) return;
    const read = await this.look();
    const find = (from: DocRead['info'], ids: string[]) => {
      const { numbers } = aligned(from.paragraphs, read.info.paragraphs);
      const all = change.ids.flatMap((one) => numbers.get(ids.indexOf(one) + 1) ?? []);
      return all.length ? [Math.min(...all), Math.max(...all)] : undefined;
    };
    const { info } = this.read!;
    const names = info.paragraphs.map((_, i) => `p${i + 1}`);
    const place = made ? find(made.after.info, made.after.ids) : find(info, names);
    if (!place) throw new Error(noteText.gone());
    await this.select(place[0], place[1], read);
  }
  private async select(at: number, to: number, { info }: DocRead) {
    const { failed } = await this.options.access.run([{ do: 'select', at, to }], info.id, false);
    if (failed) throw new Error(uiMessage(failed));
  }

  /** This request as later ones know it. */
  past(): PastTurn {
    const { say, rounds, undone, phase } = this.state;
    const changes = rounds.flatMap((round) => round.changes);
    const places = this.made.length ? placesOf(this.made[this.made.length - 1]) : [];
    return {
      words: this.options.words,
      say,
      done: [...told(changes.map(noted)), ...told(this.leftOut.map(leftOut))],
      ...(this.offered && { proposed: this.offered }),
      ...(!undone && places.length && { places }),
      ...(this.more && !undone && { left: this.more }),
      ...(phase !== 'done' && phase !== 'waiting' && { stopped: true }),
      ...(undone && { undone: true }),
    };
  }
}
/** The first of many changes, and how many more there are. */
const told = (changes: string[]) =>
  changes.length > MOST_TOLD + 1
    ? [...changes.slice(0, MOST_TOLD), `${changes.length - MOST_TOLD} more like these`]
    : changes;
/** What Word says when something fails, in the language of the page. */
/** As many paragraphs are looked at for what is deleted right before them. */
const MOST_GAPS = 120;
const MOST_CHANGES = 80;
/** Which tracked changes there are, who made them, and where. */
async function trackedIn(access: DocumentAccess, { info }: DocRead): Promise<string> {
  const { id, paragraphs, tracked } = info;
  if (!tracked) return '';
  const own = paragraphs.flatMap((one, i) => (one.tracked ? [i + 1] : []));
  const gaps = Array.from({ length: Math.min(MOST_GAPS, paragraphs.length + 1) }, (_, i) => i + 1);
  const places = [
    ...own.map((at) => ({ at, count: 1 })),
    // Paragraphs that are deleted as a whole have no number.
    ...gaps.map((at) => ({ at, count: 0 })),
  ];
  const steps = places.map((place): DocumentStep => ({ do: 'tracked', ...place }));
  const { replies } = await access.run(steps, id, false);
  const seen = new Set<string>();
  const lines = replies.flatMap(({ tracked: all = [] }, i) => {
    const { at, count } = places[i];
    const changes = all.map(({ kind, text, author }) => {
      const words = text.replace(/\s+/g, ' ').trim();
      const what = kind === 'looks' ? 'changed the look' : `${kind} “${words.slice(0, 200)}”`;
      return `${author ?? 'somebody'} ${what}`;
    });
    if (!changes.length) return [];
    const line = changes.join('; ');
    // The same one may meet two paragraphs.
    if (!count && seen.has(line)) return [];
    seen.add(line);
    return [{ at, count, line: `${count ? '' : 'before '}¶${at}: ${line}` }];
  });
  const sorted = lines.sort((a, b) => a.at - b.at || a.count - b.count).map(({ line }) => line);
  const more = sorted.length - MOST_CHANGES;
  return [...sorted.slice(0, MOST_CHANGES), ...(more > 0 ? [`and ${more} more`] : [])].join('\n');
}
const inWords = <T>(result: Promise<T>): Promise<T> =>
  result.catch((error: Error) => {
    throw new Error(uiMessage(error.message));
  });
