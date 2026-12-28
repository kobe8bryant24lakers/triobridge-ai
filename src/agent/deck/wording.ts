import { duration, t } from '../../i18n';
import { askedOf, shapeOf } from '../../presentation/apply-check';
import { originalValue, PATCH_LABELS } from '../../presentation/editing';
import type { PresentationSnapshot, ShapePatch } from '../../presentation/types';
import type { DeckChange, NewSlides } from './changes';
import { patchesOf } from './review';
import type { Step, TurnState, Why } from './turn';

/** 1、2 和 3, or 1, 2 and 3. */
function listed(words: (string | number)[]): string {
  const all = words.map(String);
  const last = all.pop() ?? '';
  return all.length ? all.join(t('、', ', ')) + t('、', ' and ') + last : last;
}
const pages = (numbers: number[]) =>
  t(`第 ${listed(numbers)} 页`, `Slide${numbers.length > 1 ? 's' : ''} ${listed(numbers)}`);
const lower = (text: string) => text.charAt(0).toLowerCase() + text.slice(1);

/** What is set on objects: text and font size. */
function setOn(patches: ShapePatch[]): string[] {
  const keys = new Set(patches.flatMap((patch) => askedOf(patch).map(([key]) => key)));
  const labels = Object.keys(PATCH_LABELS).filter((key) => keys.has(key));
  // Four places at once read as one.
  const places = ['left', 'top', 'width', 'height'].filter((key) => keys.has(key));
  return [
    ...labels.filter((key) => !places.includes(key)).map((key) => PATCH_LABELS[key]),
    ...(places.length ? [t('位置和大小', 'Position and size')] : []),
  ];
}

/** One line of what a turn does: a slide's edits together, or a slide made, moved or deleted. */
export interface ChangeLine {
  /** The changes it stands for. */
  ids: string[];
  text: string;
  /** The slide to go to: one that is there before the change. */
  slideId?: string;
  /** New slides, to be shown as pictures. */
  made?: NewSlides;
  edits: Extract<DeckChange, { kind: 'edit' }>[];
}

export function changeLines(changes: DeckChange[], before: PresentationSnapshot): ChangeLine[] {
  const at = (id: string) => before.slides.findIndex((slide) => slide.id === id) + 1;
  const lines: ChangeLine[] = [];
  const edited = [
    ...new Set(
      changes.flatMap((one) =>
        one.kind === 'edit' ? [one.patch.slideId] : one.kind === 'background' ? [one.slideId] : [],
      ),
    ),
  ].sort((a, b) => at(a) - at(b));
  for (const slideId of edited) {
    const edits = changes.filter(
      (one): one is ChangeLine['edits'][number] =>
        one.kind === 'edit' && one.patch.slideId === slideId,
    );
    const fill = changes.find((one) => one.kind === 'background' && one.slideId === slideId);
    const named = setOn(edits.map(({ patch }) => patch));
    const objects = edits.length;
    const what = [
      objects
        ? t(
            `${objects} 个对象的${listed(named)}`,
            `${listed(named.map(lower))} of ${objects} object${objects > 1 ? 's' : ''}`,
          )
        : '',
      fill ? (objects ? t('页面背景', 'and the background') : t('页面背景', 'the background')) : '',
    ]
      .filter(Boolean)
      .join(t('，', ', '));
    lines.push({
      ids: [...edits.map(({ id }) => id), ...(fill ? [fill.id] : [])],
      text: `${pages([at(slideId)])}${t('：', ': ')}${what}`,
      slideId,
      edits,
    });
  }
  for (const change of changes) {
    const line = { ids: [change.id], edits: [] };
    if (change.kind === 'rebuild') {
      const { slides } = change.made;
      const numbers = change.slideIds.map(at);
      const more = slides.length > numbers.length;
      lines.push({
        ...line,
        text: change.keep
          ? `${pages(numbers)}${t(`：新版式放在后面，原页保留`, `: a new layout after it; the original stays`)}`
          : `${pages(numbers)}${t('：', ': ')}${
              more || slides.length < numbers.length
                ? t(`换成 ${slides.length} 页新版式`, `${slides.length} slides with new layouts`)
                : t('换成新版式', slides.length > 1 ? 'new layouts' : 'a new layout')
            }`,
        slideId: change.slideIds[0],
        made: change.made,
      });
    }
    if (change.kind === 'add') {
      const n = change.made.slides.length;
      lines.push({
        ...line,
        text: change.afterId
          ? t(
              `第 ${at(change.afterId)} 页后新增 ${n} 页`,
              `${n} new slide${n > 1 ? 's' : ''} after slide ${at(change.afterId)}`,
            )
          : before.slides.length
            ? t(`最前面新增 ${n} 页`, `${n} new slide${n > 1 ? 's' : ''} at the front`)
            : t(`新增 ${n} 页`, `${n} new slide${n > 1 ? 's' : ''}`),
        slideId: change.afterId,
        made: change.made,
      });
    }
    if (change.kind === 'copy') {
      const [from, after] = [at(change.slideId), change.afterId && at(change.afterId)];
      const place = !after
        ? t(`复制第 ${from} 页到最前面`, `A copy of slide ${from} at the front`)
        : after === from
          ? t(`复制第 ${from} 页`, `A copy of slide ${from} after it`)
          : t(
              `复制第 ${from} 页到第 ${after} 页后`,
              `A copy of slide ${from} after slide ${after}`,
            );
      const patches = patchesOf(change);
      const n = patches.length;
      const named = setOn(patches);
      lines.push({
        ...line,
        text: n
          ? `${place}${t(
              `，并改 ${n} 个对象的${listed(named)}`,
              `, with ${listed(named.map(lower))} of ${n} object${n > 1 ? 's' : ''} changed`,
            )}`
          : place,
        slideId: change.slideId,
        edits: patches.map((patch, i) => ({ id: `${change.id}.${i}`, kind: 'edit', patch })),
      });
    }
    if (change.kind === 'text') {
      const { boxes } = change;
      const words = boxes[0].box.text.replace(/\s+/g, ' ');
      const some = words.length > 40 ? `${words.slice(0, 40)}…` : words;
      // Page numbers differ from slide to slide.
      const each = boxes.some(({ box }) => box.text !== boxes[0].box.text);
      const { length } = boxes;
      const where =
        length > 1 && length === before.slides.length
          ? t(`全部 ${length} 页`, `All ${length} slides`)
          : pages(boxes.map(({ slideId }) => at(slideId)));
      lines.push({
        ...line,
        text: `${where}${t(
          `：加上文字“${some}”${each ? '等' : ''}`,
          `: “${some}”${each ? ' and so on' : ''} added`,
        )}`,
        slideId: boxes[0].slideId,
      });
    }
    if (change.kind === 'erase') {
      const n = change.shapeIds.length;
      lines.push({
        ...line,
        text: `${pages([at(change.slideId)])}${t(`：去掉 ${n} 个对象`, `: ${n} object${n > 1 ? 's' : ''} taken away`)}`,
        slideId: change.slideId,
      });
    }
    if (change.kind === 'undo')
      lines.push({
        ...line,
        text: t(
          change.requests > 1 ? `撤销前 ${change.requests} 次要求的改动` : '撤销上一次要求的改动',
          `The changes of the last ${change.requests > 1 ? `${change.requests} requests` : 'request'} taken back`,
        ),
      });
    if (change.kind === 'delete')
      lines.push({
        ...line,
        text: t(
          `删除${pages(change.slideIds.map(at))}`.replace(/ ?页$/, ' 页'),
          `${pages(change.slideIds.map(at))} deleted`,
        ),
      });
    if (change.kind === 'move')
      lines.push({
        ...line,
        text: `${pages(change.slideIds.map(at))}${
          change.afterId
            ? t(`移到第 ${at(change.afterId)} 页后`, ` moved after slide ${at(change.afterId)}`)
            : t('移到最前面', ' moved to the front')
        }`,
        slideId: change.slideIds[0],
      });
  }
  // In the order of the slides. What comes after a slide follows what is done to it.
  const place = (change: DeckChange) => {
    if (change.kind === 'edit') return at(change.patch.slideId);
    if (change.kind === 'background' || change.kind === 'erase') return at(change.slideId);
    if (change.kind === 'text') return at(change.boxes[0].slideId);
    if (change.kind === 'add' || change.kind === 'copy')
      return change.afterId ? at(change.afterId) + 0.5 : 0;
    if (change.kind === 'undo') return 0;
    return at(change.slideIds[0]);
  };
  const places = new Map(changes.map((change) => [change.id, place(change)]));
  return lines.sort((a, b) => places.get(a.ids[0])! - places.get(b.ids[0])!);
}

/** What each object of a line had, and gets. */
export function valuesOf(line: ChangeLine, before: PresentationSnapshot) {
  return line.edits.map(({ id, patch }) => {
    const shape = shapeOf(before, patch);
    const words = shape?.text?.replace(/\s+/g, ' ').trim();
    return {
      id,
      object: words ? (words.length > 32 ? `${words.slice(0, 32)}…` : words) : (shape?.name ?? ''),
      values: askedOf(patch).map(([key, to]) => ({
        key,
        from: shape && originalValue(shape, key),
        to,
      })),
    };
  });
}

/** Why changes went back to the model, or wait for the person. */
export function reason(why: Why, some: string[] = []): string {
  const figures = some.slice(0, 5).join(t('、', ', '));
  const reasons: Record<Why, string> = {
    cannot: t('有的改动做不到', 'something can’t be done'),
    beyond: t('改到了选中内容以外', 'it went beyond the selection'),
    looks: t('有的内容放不下或会重叠', 'something wouldn’t fit or would overlap'),
    lost: t('会丢掉原有的数字', 'figures would get lost'),
    unknown: t(`${figures} 找不到出处`, `no source for ${figures}`),
    empty: t('没有给出改动', 'it gave no changes'),
    fewer: t('会少掉没说要删的页', 'slides would go that nobody asked to delete'),
    apart: t('另做了一份，而不是改这一份', 'it made another deck instead of improving this one'),
    together: t('这几页还没有合在一起', 'the slides weren’t put together'),
    beside: t('另加了一页，而不是改这一页', 'it added a slide instead of changing this one'),
    number: t('页数和要求的不一样', 'the number of slides wasn’t the one asked for'),
    background: t('要改没有提到的背景', 'it changed backgrounds nobody asked about'),
    quote: t('编了别人的话', 'it made up somebody’s words'),
    other: t('可能改错了页', 'it may have been the wrong slide'),
    figures: t('会把原有的数字改成别的', 'it would make other figures of those there are'),
    numbers: t('改的不是页码', 'it isn’t about the page numbers'),
  };
  return reasons[why];
}

/** A step of the thought process in a line. What the model thought goes under it. */
export function stepText(step: Step): string {
  const some = (n: number, noun: string) => `${n} ${noun}${n === 1 ? '' : 's'}`;
  switch (step.kind) {
    case 'read': {
      const { slides, selected, objects } = step;
      if (!slides) return t('演示稿还是空的', 'The deck is still empty');
      const read = t(`读了 ${slides} 页`, `Read ${some(slides, 'slide')}`);
      if (!selected.length || selected.length === slides) return read;
      const at = pages(selected);
      return objects
        ? t(
            `${read}，选中的是${at}的 ${objects} 个对象`,
            `${read}; ${some(objects, 'object')} on ${lower(at)} ${objects === 1 ? 'is' : 'are'} selected`,
          )
        : t(
            `${read}，选中的是${at}`,
            `${read}; ${lower(at)} ${selected.length === 1 ? 'is' : 'are'} selected`,
          );
    }
    case 'thought':
      return t(`思考了 ${duration(step.seconds)}`, `Thought for ${duration(step.seconds)}`);
    case 'returned': {
      const why = step.why.map((one) => reason(one, step.figures)).join(t('；', '; '));
      return t(`重新考虑：${why}`, `Thought again: ${why}`);
    }
    case 'misread':
      return t(
        '回答读不出来，请模型重写',
        'The answer couldn’t be read, so the model wrote it again',
      );
    case 'undone':
      return t(
        step.requests > 1 ? `撤销了前 ${step.requests} 次要求的改动` : '撤销了上一次要求的改动',
        `Took back the changes of the last ${step.requests > 1 ? `${step.requests} requests` : 'request'}`,
      );
    case 'made':
      return `${t(
        `做了 ${step.changes} 项改动，检查结果`,
        `Made ${some(step.changes, 'change')} and checked the result: `,
      )}${
        step.issues
          ? t(`发现 ${step.issues} 处要留意`, `${some(step.issues, 'thing')} to look at`)
          : t('没有发现问题', 'nothing wrong')
      }`;
    case 'deck':
      return t(
        `规划并写好了 ${step.slides} 页，用了 ${duration(step.seconds)}`,
        `Planned and wrote ${some(step.slides, 'slide')} in ${duration(step.seconds)}`,
      );
  }
}

/** What a turn is doing right now. */
export function phaseLabel(
  { phase, change }: Pick<TurnState, 'phase' | 'change'>,
  before?: PresentationSnapshot,
): string {
  const at = (ids: string[]) =>
    ids.map((id) => (before?.slides.findIndex((slide) => slide.id === id) ?? -1) + 1);
  switch (phase) {
    case 'reading':
      return t('正在读取演示稿', 'Reading the deck');
    case 'planning':
      return t('正在规划页面', 'Planning the slides');
    case 'building':
      return t('正在写每一页', 'Writing the slides');
    case 'checking':
      return t('正在检查结果', 'Checking the result');
    case 'changing':
      if (change?.kind === 'rebuild')
        return t(
          `正在重做${pages(at(change.slideIds))}`.replace(/ ?页$/, ' 页'),
          `Rebuilding ${lower(pages(at(change.slideIds)))}`,
        );
      if (change?.kind === 'add')
        return t(
          `正在插入 ${change.made.slides.length} 页`,
          `Adding ${change.made.slides.length} slide${change.made.slides.length > 1 ? 's' : ''}`,
        );
      if (change?.kind === 'text') return t('正在加上文字', 'Adding text');
      if (change?.kind === 'erase') return t('正在去掉对象', 'Taking objects away');
      if (change?.kind === 'undo') return t('正在撤销', 'Undoing');
      if (change?.kind === 'copy') return t('正在复制页面', 'Copying a slide');
      if (change?.kind === 'delete') return t('正在删除页面', 'Deleting slides');
      if (change?.kind === 'move') return t('正在移动页面', 'Moving slides');
      return t('正在修改', 'Making the changes');
    default:
      return t('正在思考怎么做', 'Working out what to do');
  }
}
