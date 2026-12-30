// Comments, and tracked changes that are there.
import {
  outside,
  paragraphIn,
  paragraphsIn,
  quoted,
  refuse,
  same,
  textIn,
  type Change,
  type Desk,
  type Fields,
} from './desk';
import { whereIn } from './ops-words';

export function comment(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const text =
    textIn(one.text ?? one.comment)?.trim() || refuse('say in text what the comment says');
  const on = textIn(one.on ?? one.find);
  const at = one.p === undefined && on ? holding(desk, on) : paragraphIn(one.p, desk);
  if (!draft.touches(at)) outside();
  const { text: was } = draft.paragraphs[at - 1];
  const [part] = on ? whereIn(was, on) : [];
  if (on && !part)
    refuse(`${draft.shown(at)} doesn’t have ${quoted(on)}. It reads: ${quoted(was, 300)}`);
  const steps = draft.make({ do: 'comment', at, was, ...(part && { part }), text });
  return {
    kind: 'comment',
    ids: [draft.ids[at - 1]],
    on: part ? was.slice(part.from, part.to) : was,
    text,
    steps,
  };
}
function holding({ draft }: Desk, on: string): number {
  const at = draft.paragraphs.findIndex(({ text }) => whereIn(text, on).length > 0) + 1;
  return at || refuse(`${quoted(on)} is nowhere in the document`);
}
/** Comments that are there, by their names or all of them. */
function commentsIn(value: unknown, { draft }: Desk) {
  const { comments } = draft.read.info;
  if (/^(?:all|全部|所有)$/i.test(String(value)))
    return comments.filter(({ resolved }) => !resolved);
  return [value].flat().map((one) => {
    const own = comments.find(({ id }) => id === String(one));
    const some = comments.slice(0, 8).map(({ id }) => id);
    return (
      own ??
      refuse(
        `there is no comment ${String(one)}. ${some.length ? `There ${some.length > 1 ? 'are' : 'is'} ${some.join(', ')}` : 'There are none'}`,
      )
    );
  });
}
export function reply(desk: Desk, one: Fields): Change {
  const [own] = commentsIn(one.comment ?? one.id, desk);
  const text = textIn(one.text)?.trim() || refuse('say in text what the answer says');
  const steps = desk.draft.make({ do: 'reply', id: own.id, text });
  return {
    kind: 'reply',
    comment: own.id,
    on: own.text,
    text,
    steps,
    ids: [desk.draft.ids[own.at - 1]],
  };
}
export function resolve(desk: Desk, one: Fields): Change {
  const all = commentsIn(one.comment ?? one.id ?? 'all', desk).filter(({ resolved }) => !resolved);
  if (!all.length) same();
  const steps = all.flatMap(({ id }) => desk.draft.make({ do: 'resolve', id, on: true }));
  return {
    kind: 'resolve',
    comments: all.map(({ id }) => id),
    ids: all.map(({ at }) => desk.draft.ids[at - 1]),
    steps,
  };
}

/** Accepts or rejects tracked changes that are there. */
export function settle(desk: Desk, one: Fields): Change {
  const { draft } = desk;
  const given = String(one.do ?? one.how ?? '').toLowerCase();
  if (!/accept|reject|接受|拒绝/.test(given)) refuse('do is accept or reject');
  const how = /accept|接受/.test(given) ? ('accept' as const) : ('reject' as const);
  const { paragraphs, tracked } = draft.read.info;
  if (!tracked) refuse('there are no tracked changes');
  const named = paragraphsIn(one.p, desk);
  if (!named) {
    const all = paragraphs.flatMap((own, i) => (own.tracked ? [`p${i + 1}`] : []));
    // From the first to the last: what is deleted as a whole has no number.
    const count = draft.paragraphs.length;
    const steps = [
      { do: 'settle' as const, at: count + 1, count: 0, how },
      { do: 'settle' as const, at: 1, count, how },
      { do: 'settle' as const, at: 1, count: 0, how },
    ];
    return { kind: 'settle', how, count: tracked, ids: all, steps };
  }
  const own = named.filter((at) => draft.paragraphs[at - 1].tracked);
  if (!own.length) refuse('there are no tracked changes in these paragraphs');
  const steps = own.map((at) => ({ do: 'settle' as const, at, count: 1, how }));
  return { kind: 'settle', how, count: own.length, ids: own.map((at) => draft.ids[at - 1]), steps };
}
