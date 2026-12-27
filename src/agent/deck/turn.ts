import { t } from '../../i18n';
import { asksForWholeSlide, slideScope } from '../../core/intent';
import { ModelError } from '../../core/model-client';
import type { ChatMessage, CompletionPurpose } from '../../core/types';
import { askedOf } from '../../presentation/apply-check';
import type {
  MaterialContext,
  PresentationAccess,
  PresentationSnapshot,
} from '../../presentation/types';
import type { Applied, DeckEditor } from './apply';
import { buildDeck } from './builder';
import {
  resolveChanges,
  slidesNeeded,
  type DeckAbilities,
  type DeckChange,
  type Only,
  type Resolved,
} from './changes';
import { completeSlides, readDeck, slidesNamed, type DeckRead } from './map';
import {
  correction,
  deckMessages,
  misread,
  TOO_LONG,
  type PastTurn,
  type Progress,
} from './prompt';
import { afterChanges, lostFigures, reviewDeck, tellIssue } from './review';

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
}
/** Changes that were made in one go. */
export interface Round {
  changes: DeckChange[];
  before: PresentationSnapshot;
  applied: Applied;
}
export interface TurnState {
  phase:
    'reading' | 'thinking' | 'planning' | 'building' | 'changing' | 'checking' | 'waiting' | 'done';
  /** While changing: the slide being made, moved or taken out. */
  change?: DeckChange;
  /** What was read: how many slides, and the numbers of the selected ones. */
  deck?: { slides: number; selected: number[]; objects: number };
  /** The model's words: the latest, and those of the parts before it. */
  say: string;
  earlier: string[];
  rounds: Round[];
  proposal?: Proposal;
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
interface Answer {
  raw: string;
  say: string;
  changes: unknown;
  read: number[];
  more?: string;
  /** The request means more than the selected objects. */
  beyond?: boolean;
}

/** Reads the model's answer. Plain words are an answer too; anything else unreadable is none. */
function readAnswer(raw: string): Answer | undefined {
  const [from, to] = [raw.indexOf('{'), raw.lastIndexOf('}')];
  if (from < 0) return raw.trim() ? { raw, say: raw.trim(), changes: [], read: [] } : undefined;
  try {
    const value = JSON.parse(raw.slice(from, to + 1)) as Record<string, unknown>;
    if (typeof value.say !== 'string' && !Array.isArray(value.changes)) return undefined;
    const { say, changes, read, more, beyond } = value;
    return {
      raw,
      say: typeof say === 'string' ? say.trim() : '',
      changes,
      read: Array.isArray(read) ? read.map(Number).filter(Number.isInteger) : [],
      ...(typeof more === 'string' && more.trim()
        ? { more: more.trim() }
        : more === true && { more: 'the rest' }),
      ...(beyond === true && { beyond }),
    };
  } catch {
    return undefined;
  }
}

/** What a request may change when objects are selected, unless its words name more. */
function selectionFor(read: DeckRead, words: string): Only | undefined {
  const { selectedSlides, selectedObjects, snapshot } = read;
  if (!selectedObjects.length || asksForWholeSlide(words) || slideScope(words) === 'all')
    return undefined;
  if (slidesNamed(words, snapshot.slides.length).length) return undefined;
  return { slideId: selectedSlides[0], shapeIds: selectedObjects };
}

/** A change in a few words for the model, which reads them in later requests. */
function noted(change: DeckChange, { slides }: PresentationSnapshot): string {
  const at = (id: string) => slides.findIndex((slide) => slide.id === id) + 1;
  const list = (ids: string[]) => `slide ${ids.map(at).join(', ')}`;
  const made = (titles: { title: string }[]) => titles.map(({ title }) => `“${title}”`).join(', ');
  switch (change.kind) {
    case 'edit': {
      const { slideId, shapeId } = change.patch;
      return `slide ${at(slideId)} #${shapeId}: ${askedOf(change.patch)
        .map(([key]) => key)
        .join(', ')}`;
    }
    case 'background':
      return `slide ${at(change.slideId)}: background`;
    case 'rebuild':
      return `${list(change.slideIds)} made again as ${made(change.made.slides)}`;
    case 'add':
      return `added ${made(change.made.slides)} ${change.afterId ? `after slide ${at(change.afterId)}` : 'at the front'}`;
    case 'copy':
      return `copied slide ${at(change.slideId)} ${change.afterId ? `after slide ${at(change.afterId)}` : 'to the front'}`;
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
  private figuresAsked = false;
  /** An answer that went back, and why. It is over once something is applied. */
  private extra: ChatMessage[] = [];
  /** What is seen to be wrong after the changes, for the model to put right. */
  private problems: string[] = [];
  private promises = 0;
  private wanted: number[] = [];
  /** The selected objects, until the request turns out to mean more. */
  private selection?: Only;
  /** What the person left out of a proposal. */
  private leftOut: string[] = [];
  private more?: string;
  /** What is still to be taken back, once Undo was pressed. */
  private back?: { steps: Applied['undo']; left: number };

  constructor(options: TurnOptions) {
    this.options = options;
    const { capabilities, remove, copy } = options.access;
    this.can = {
      insert: capabilities.insert,
      remove: Boolean(remove),
      reorder: capabilities.reorder,
      backgrounds: Boolean(capabilities.backgrounds),
      copy: Boolean(copy),
    };
  }

  private set(next: Partial<TurnState>) {
    this.state = { ...this.state, ...next };
    this.options.onChange(this.state);
  }

  /**
   * Reads the deck and does what is asked, or proposes it. It rejects when it is stopped or
   * something fails. Run again, it goes on from what is done.
   */
  async run(signal: AbortSignal): Promise<void> {
    this.set({ phase: 'reading' });
    const read = await readDeck(this.options.access);
    check(signal);
    if (!this.first) this.selection = selectionFor(read, this.options.words);
    this.first ??= read;
    this.read = read;
    this.extra = [];
    const { slides } = read.snapshot;
    this.set({
      deck: {
        slides: slides.length,
        selected: read.selectedSlides.map((id) => slides.findIndex((one) => one.id === id) + 1),
        objects: read.selectedObjects.length,
      },
    });
    await this.goOn(signal);
  }

  private async goOn(signal: AbortSignal): Promise<void> {
    while (this.asked < MOST_ROUNDS) {
      const answer = await this.ask(signal);
      const { context } = this.options;
      if (answer.beyond) this.selection = undefined;
      await this.complete(slidesNeeded(answer.changes, this.read!));
      check(signal);
      const { can, selection: only } = this;
      const resolved = resolveChanges(answer.changes, this.read!, { context, can, only });
      if (resolved.deck && !only) {
        this.speak(answer.say);
        this.extra = [];
        if (!this.options.automatic) {
          this.set({ builder: resolved.deck });
          break;
        }
        const changes = await buildDeck(resolved.deck, this.read!, {
          context,
          ask: this.options.request,
          signal,
          progress: (phase) => this.set({ phase }),
          canRemove: this.can.remove,
        });
        await this.carryOut(changes, signal);
        break;
      }
      const problems = this.foreseen(resolved);
      if (problems.length && this.corrections < MOST_CORRECTIONS) {
        this.corrections++;
        this.extra = [...this.extra, ...correction(answer.raw, problems)];
        continue;
      }
      this.speak(answer.say);
      this.extra = [];
      this.corrections = 0;
      this.more = answer.more;
      this.wanted = answer.read;
      this.omit(resolved);
      const { changes } = resolved;
      if (changes.length && !this.options.automatic) {
        this.set({ phase: 'waiting', proposal: { changes, before: this.read!.snapshot } });
        return;
      }
      if (changes.length) await this.carryOut(changes, signal);
      this.promises = changes.length || this.wanted.length ? 0 : this.promises + 1;
      if (this.promises > MOST_PROMISES || !this.hasMore(Boolean(changes.length))) {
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
    this.set({ phase: 'done', change: undefined });
  }

  private note(...notes: (() => string)[]) {
    this.set({ omitted: [...this.state.omitted, ...notes] });
  }

  /** Whether to ask again. */
  private hasMore(changed: boolean): boolean {
    const { snapshot } = this.read!;
    this.problems = changed ? this.seen().map((issue) => tellIssue(issue, snapshot).model) : [];
    const repair = this.problems.length > 0 && this.repairs < MOST_REPAIRS;
    if (repair && !this.more) this.repairs++;
    return Boolean(this.more) || repair || this.wanted.length > 0;
  }
  /** What has become of the request so far, once there is something to say. */
  private get progress(): Progress | undefined {
    const done = [
      ...this.state.rounds.flatMap(({ changes, before }) =>
        changes.map((change) => noted(change, before)),
      ),
      ...this.leftOut.map((one) => `left out by the person: ${one}`),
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

  private async ask(signal: AbortSignal): Promise<Answer> {
    const { words, context, automatic, turns, request } = this.options;
    const { length } = this.read!.snapshot.slides;
    await this.complete([...this.wanted, ...slidesNamed(words, length)]);
    for (let misses = 0; ; misses++) {
      check(signal);
      this.set({ phase: 'thinking', change: undefined });
      this.asked++;
      const messages = deckMessages({
        words,
        read: this.read!,
        context,
        can: this.can,
        automatic,
        turns,
        progress: this.progress,
        wanted: this.wanted,
        only: Boolean(this.selection),
      });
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
      if (answer) return answer;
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

  /** Tells the person what the model asked for and didn't get, after it was told why. */
  private omit({ refused, beyond, deck }: Resolved) {
    const only = this.selection;
    const objects = only?.shapeIds.length ?? 0;
    const more = beyond.length + (only && deck ? 1 : 0);
    const omitted = [
      ...(more
        ? [
            () =>
              t(
                `只改选中的 ${objects} 个对象，没有采用对其他内容的 ${more} 项改动。`,
                `Only the ${objects} selected object${objects > 1 ? 's' : ''}. ${more} change${more > 1 ? 's' : ''} to anything else ${more > 1 ? 'were' : 'was'} left out.`,
              ),
          ]
        : []),
      ...(refused.length
        ? [
            () =>
              t(
                `有 ${refused.length} 项改动做不到，已略过。`,
                `${refused.length} change${refused.length > 1 ? 's' : ''} couldn’t be made and ${refused.length > 1 ? 'were' : 'was'} left out.`,
              ),
          ]
        : []),
    ];
    if (omitted.length) this.note(...omitted);
  }

  /** What is wrong with changes before any of them is made. */
  private foreseen({ changes, refused, beyond, deck }: Resolved): string[] {
    const only = this.selection;
    const { snapshot } = this.read!;
    const number = (id: string) => snapshot.slides.findIndex((slide) => slide.id === id) + 1;
    const gone = new Set(changes.flatMap((one) => (one.kind === 'delete' ? one.slideIds : [])));
    const replaced = new Set(
      changes.flatMap((one) => (one.kind === 'rebuild' && !one.keep ? one.slideIds : [])),
    );
    const next = afterChanges(snapshot, changes);
    const wider = [...beyond.map((one) => noted(one, snapshot)), ...(deck ? ['a deck'] : [])];
    const problems = [
      ...refused,
      ...(only && wider.length
        ? [
            `Only the selected objects may change (slide ${number(only.slideId)}: ${only.shapeIds.map((id) => `#${id}`).join(', ')}), but these go further: ${wider.join('; ')}. Leave them out. If the request clearly means more than the selection, answer with all changes and "beyond": true.`,
          ]
        : []),
      ...reviewDeck(snapshot, next, edited(changes)).map((issue) => tellIssue(issue, next).model),
    ];
    // A slide that is asked to go takes its figures with it.
    const without = (deck: PresentationSnapshot, ids: Set<string>) => ({
      ...deck,
      slides: deck.slides.filter(({ id }) => !ids.has(id)),
    });
    const written = changes.flatMap((one) =>
      one.kind === 'add' || one.kind === 'rebuild'
        ? [
            JSON.stringify(one.made.slides),
            JSON.stringify(
              one.made.context.materials.map(({ id, tables }) => id === 'given' && tables),
            ),
          ]
        : [],
    );
    const lost = this.figuresAsked
      ? []
      : lostFigures(
          without(snapshot, gone),
          without(without(next, gone), replaced),
          written.join('\n'),
        );
    if (lost.length) {
      this.figuresAsked = true;
      problems.push(
        `These figures would be gone from the deck: ${lost.join(', ')}. Put them back, unless the person asked for that.`,
      );
    }
    return problems;
  }

  /** What is wrong on the slides changed so far, that wasn't when the request was sent. */
  private seen() {
    const changed = this.state.rounds.flatMap(({ changes }) => edited(changes));
    return reviewDeck(this.first!.snapshot, this.read!.snapshot, changed);
  }

  private async carryOut(changes: DeckChange[], signal: AbortSignal) {
    const before = this.read!;
    this.set({ phase: 'changing', change: undefined });
    const applied = await this.options.editor.apply(before, changes, {
      signal,
      progress: (_kind, change) => this.set({ phase: 'changing', change }),
    });
    this.read = applied.read;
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
    for (const id of applied.kept) {
      const number = was.slides.findIndex((slide) => slide.id === id) + 1;
      this.note(() =>
        t(
          `第 ${number} 页在读取后改过，所以原页保留，新页在它后面。`,
          `Slide ${number} was changed after it was read, so it stays, before the new one.`,
        ),
      );
    }
    const { snapshot } = this.read;
    this.set({ issues: this.seen().map((issue) => tellIssue(issue, snapshot)) });
    if (applied.failed !== undefined) throw applied.failed;
    if (applied.stopped) check(signal);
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
      if (this.state.rounds.length > length) this.set({ proposal: undefined });
    }
    if (this.hasMore(true)) await this.goOn(signal);
    else this.set({ phase: 'done' });
  }

  /** The deck as it was when the request was sent. */
  get deck(): PresentationSnapshot | undefined {
    return this.read?.snapshot;
  }

  /** The selected objects this is about, when it is about them only. */
  get only(): string[] | undefined {
    return this.selection?.shapeIds;
  }

  /** Makes what is still to come without asking. */
  dontAsk() {
    this.options.automatic = true;
  }

  /** Lets a proposal go. */
  discard() {
    this.set({ phase: 'done', proposal: undefined, discarded: true });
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
    this.set({ phase: 'done', proposal: undefined, undone: { left: back.left } });
  }

  /** This request as later ones know it. */
  past(): PastTurn {
    const { say, rounds, undone, builder } = this.state;
    return {
      words: this.options.words,
      say,
      done: [
        ...rounds.flatMap(({ changes, before }) => changes.map((change) => noted(change, before))),
        ...(builder ? [`a deck of ${builder.pages} slides went to the deck builder`] : []),
      ],
      ...(this.more && !undone && { left: this.more }),
      ...(undone && { undone: true }),
    };
  }
}

/** The slides whose objects are changed, not made anew. */
const edited = (changes: DeckChange[]): string[] => [
  ...new Set(
    changes.flatMap((one) =>
      one.kind === 'edit' ? [one.patch.slideId] : one.kind === 'background' ? [one.slideId] : [],
    ),
  ),
];
function check(signal: AbortSignal) {
  if (signal.aborted) throw new DOMException('Stopped', 'AbortError');
}
