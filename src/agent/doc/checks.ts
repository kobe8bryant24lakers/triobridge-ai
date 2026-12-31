// What is wrong with the changes of an answer before any of them is made, in the model's terms.
import type { GivenAnswer } from '../shared/answer';
import { DONE } from '../shared/words';
import type { DocChange } from './desk';
import type { Resolved } from './changes';
import { placesOf } from './map';
import { isWithin, type Stretch } from './read';
import type { Wanted } from './wanted';

/** Why an answer goes back to the model. */
export type Why =
  /** It can't be done, or is outside of what is selected. */
  | 'cannot'
  | 'beyond'
  /** Figures would get lost, or come from nowhere. */
  | 'lost'
  | 'unknown'
  /** Something would go that nobody asked for. */
  | 'gone'
  /** Something would change that the request isn't about. */
  | 'elsewhere'
  /** Texts are for other paragraphs. */
  | 'misfit'
  /** The new text is in another language than the document. */
  | 'language'
  /** Proofreading would write a text anew. */
  | 'much'
  /** A term that is to go is still there. */
  | 'terms'
  /** Longer words would change with a term that is a part of them. */
  | 'compound'
  /** It isn't where it was to be. */
  | 'place'
  /** New text speaks of itself. */
  | 'meta'
  /** Several remarks are in one comment. */
  | 'lumped'
  /** Some of what is to be translated isn't. */
  | 'left'
  /** Comments that were dealt with have no answer. */
  | 'unanswered'
  /** There are no changes, or it is like that already. */
  | 'empty'
  | 'needless'
  /** Instead of an answer it says what it is going to do, or has done. */
  | 'question';
export interface Problem {
  why: Why;
  text: string;
  /** The figures or the words it is about, for the person. */
  figures?: string[];
  /** It is only asked about once, however often the answer went back before. */
  once?: boolean;
  /** The operations it is about, by their place. */
  about?: number[];
}
export const operationsOf = ({ changes }: GivenAnswer): unknown[] =>
  Array.isArray(changes) ? changes : [];
export const asksForChanges = (answer: GivenAnswer) =>
  answer.broken.length > 0 || operationsOf(answer).length > 0;
/** Whether it only says that something was done. */
export const claims = (answer: GivenAnswer) => !asksForChanges(answer) && DONE.test(answer.say);

/** Remarks with a line and a number for each. */
const isSeveral = (text: string) =>
  text.length > 150 && (text.match(/^\s*(?:\d{1,2}[.)、]|[-*•])\s*\S/gm)?.length ?? 0) > 1;

export interface Checking {
  wants: Wanted;
  /** Something was made for the request already. */
  isMade: boolean;
  /** It is shown in parts, and there are others to come. */
  hasNext: boolean;
  /** The part that is shown. */
  shown: Stretch;
  /** What is selected, when only that may change. */
  within?: Stretch;
  /** Whether the model hasn't been asked about something yet. */
  firstTime: (about: Why) => boolean;
}
export function foreseen(
  { wants, isMade, hasNext, shown, within, firstTime }: Checking,
  resolved: Resolved,
  answer: GivenAnswer,
): Problem[] {
  const { changes, refused, beyond, same, ids, before, after } = resolved;
  const problems: Problem[] = [];
  const numbers = (own: string[]) => {
    const at = own.map((id) => Number(/^p(\d+)$/.exec(id)?.[1] ?? 0)).filter(Boolean);
    return at.length ? placesOf(at) : 'the new text';
  };
  const opsOf = (some: DocChange[]) => [...new Set(some.map(({ op }) => op))];
  if (refused.length)
    problems.push({
      why: 'cannot',
      text: refused.join('\n'),
      about: refused.map((text) => parseInt(text, 10) - 1),
    });
  if (beyond.length && firstTime('beyond'))
    problems.push({
      ...{ why: 'beyond', about: beyond.map(({ op }) => op) },
      text: 'Some operations are about other text than what is selected. Only the selected text may change. If the request really means more than that, add "beyond":true to your answer.',
    });
  const [language] = wants.inAnotherLanguage(changes);
  if (language && firstTime('language'))
    problems.push({
      why: 'language',
      text: `The document is in ${language}. Write the new text in ${language}: nobody asked for a translation.`,
    });
  const lost = wants.lostFigures(changes);
  if (lost.length && firstTime('lost'))
    problems.push({
      why: 'lost',
      figures: lost.flatMap(({ figures }) => figures),
      about: opsOf(
        changes.filter((one) => one.ids.some((id) => lost.some((own) => own.id === id))),
      ),
      text: lost
        .map(
          ({ id, figures }) =>
            `${numbers([id])} no longer has ${figures.join(', ')}. Keep every figure, unless the person wants it out.`,
        )
        .join('\n'),
    });
  const unknown = wants.fromNowhere(changes);
  if (unknown.length && firstTime('unknown'))
    problems.push({
      ...{ why: 'unknown', figures: unknown },
      text: `These figures are nowhere in the document, the files or the conversation: ${unknown.join(', ')}. Leave them out, or put a blank there such as [amount].`,
    });
  const misfits = wants.misfits(changes);
  if (misfits.length && firstTime('misfit')) {
    const own = (text: string) => `“${text.length > 60 ? `${text.slice(0, 60)}…` : text}”`;
    problems.push({
      ...{ why: 'misfit', about: [...new Set(misfits.map(({ op }) => op))] },
      text: `These texts don’t fit the paragraphs they are for: ${misfits
        .slice(0, 6)
        .map((one) => `${numbers([one.id])} ${own(one.was)} would read ${own(one.now)}`)
        .join(
          '; ',
        )}. Look up the number of each paragraph in the document as it is shown, and give each the text that belongs there.`,
    });
  }
  const elsewhere = wants.elsewhere(changes);
  if (elsewhere.at.length && firstTime('elsewhere'))
    problems.push({
      ...{ why: 'elsewhere', about: elsewhere.ops },
      text: `The request isn’t about ${placesOf(elsewhere.at)}, and this changes it as well. Leave all else as it is. If the request does mean it, give your answer once more.`,
    });
  const wrong = new Set(misfits.map(({ op }) => op));
  const gone = wants.unasked(changes, resolved).filter(({ op }) => !wrong.has(op));
  if (gone.length && firstTime('gone'))
    problems.push({
      ...{ why: 'gone', about: opsOf(gone) },
      text: `Nobody asked to take text away, and this deletes or shortens ${gone.map((one) => numbers(one.ids)).join(', ')}. Keep what is there, unless the request means that.`,
    });
  const much = wants.tooMuch(changes);
  if (much.length && firstTime('much'))
    problems.push({
      ...{
        why: 'much',
        about: opsOf(changes.filter((one) => one.ids.some((id) => much.includes(id)))),
      },
      text: `Only mistakes are to be corrected, and ${numbers(much)} would be written anew. Use edit for the words that are wrong, and leave the others as they are.`,
    });
  const meta = wants.aboutItself(changes);
  if (meta.length && firstTime('meta'))
    problems.push({
      why: 'meta',
      text: `This would stand in the document: ${meta.map((text) => `“${text}”`).join(', ')}. Write only the text itself there. What you have to say about it goes into say.`,
    });
  const untranslated = wants
    .untranslated(changes, before.info.paragraphs, within)
    .filter((at) => !hasNext || isWithin(at, shown));
  if (untranslated.length && firstTime('left'))
    problems.push({
      why: 'left',
      text: `${placesOf(untranslated)} would stay as they are, in the other language. Translate them as well: a rewrite with "p":"1-5" takes a line for each of these paragraphs. If they are to stay, leave it so.`,
    });
  const answers = changes.some(({ kind }) => ['reply', 'resolve', 'uncomment'].includes(kind));
  const open = before.info.comments.filter(({ resolved }) => !resolved).map(({ id }) => id);
  if (wants.aboutComments && changes.length && !answers && open.length && firstTime('unanswered'))
    problems.push({
      why: 'unanswered',
      text: before.info.plainComments
        ? `Take out with delete those of ${open.slice(0, 20).join(', ')} that are dealt with, and say in say what is still open. The other changes stay as they are.`
        : `Say with reply what was done about ${open.slice(0, 20).join(', ')}, a line for each, or why nothing was: those who wrote them want to know. The other changes stay as they are.`,
    });
  const lumped = changes.filter((one) => one.kind === 'comment' && isSeveral(one.text));
  if (lumped.length && firstTime('lumped'))
    problems.push({
      ...{ why: 'lumped', about: opsOf(lumped) },
      text: 'This comment has several remarks in it. Give each of them a comment of its own, on the words that it is about: on is what is written there.',
    });
  const compound = wants.compounds(changes);
  if (compound && firstTime('compound'))
    problems.push({
      why: 'compound',
      text: `“${compound.term}” is also a part of ${compound.words.join(', ')} (${placesOf(compound.at)}). Where that is a word of its own, give it in except: it stays then.`,
    });
  const left = changes.length && !hasNext ? wants.termsLeft(after.paragraphs) : [];
  if (left.length && firstTime('terms'))
    problems.push({
      why: 'terms',
      text: left
        .map(
          ({ from, to, at }) =>
            `“${from}” would still be in ${placesOf(at)}. To change it everywhere use {"op":"replace","find":"${from}","with":"${to}"}, with longer words that have to stay in except.`,
        )
        .join('\n'),
    });
  if (wants.isMisplaced(changes, ids, after.paragraphs) && firstTime('place'))
    problems.push({
      why: 'place',
      text: 'They want it at the top: after the title, or before the first paragraph when there is none.',
    });
  const beside = hasNext ? undefined : wants.notBeside(resolved);
  if (beside && firstTime('place')) problems.push({ why: 'place', text: beside });
  else if (!changes.length && !refused.length && !beyond.length && !isMade) {
    if (same && firstTime('needless'))
      problems.push({
        why: 'needless',
        once: true,
        text: 'All of this is like that already. If nothing has to be changed, say so and leave changes empty.',
      });
    else if (!same && !wants.question && claims(answer) && firstTime('empty'))
      problems.push({
        why: 'empty',
        text: 'You say that something was done, but there are no changes. Give the operations that do it, or say that nothing had to be changed.',
      });
    else if (!same && !answer.say && !answer.read.length && firstTime('empty'))
      problems.push({
        why: 'empty',
        text: 'There is neither an answer nor a change. Give one of them.',
      });
  }
  return problems;
}
