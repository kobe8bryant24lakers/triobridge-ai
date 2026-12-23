import { t } from '../i18n';
import { askedOf, shapeOf } from '../presentation/apply-check';
import { PATCH_LABELS } from '../presentation/editing';
import type {
  AppliedEdit,
  EditProposal,
  LeftChange,
  PresentationSnapshot,
} from '../presentation/types';
import { AlertCircle, Info } from '../ui/icons';

/** A value in the list of changes, or `empty` for one that is mixed, missing or cleared. */
export function displayValue(value: unknown, empty: string) {
  if (typeof value === 'number')
    return t(`${Number(value.toFixed(2))} 磅`, `${Number(value.toFixed(2))} pt`);
  return value === null || value === undefined || value === '' ? empty : String(value);
}

/** What an Apply didn't do as asked, with the names the list of changes gave each object. */
export interface EditOutcome {
  /** Without an object, it is the slide's background. */
  left: { slide: number; object?: string; why: LeftChange['why'] }[];
  differs: { slide: number; object: string; key: string; asked: unknown; now: unknown }[];
}

export function editOutcome(
  snapshot: PresentationSnapshot,
  proposal: EditProposal,
  { left, differs }: AppliedEdit,
): EditOutcome {
  const named = (at: { slideId: string; shapeId?: string }) => ({
    slide: snapshot.slides.find(({ id }) => id === at.slideId)!.index + 1,
    object: at.shapeId && (shapeOf(snapshot, at)?.name || at.shapeId),
  });
  return {
    left: left.map((change) => ({ ...named(change), why: change.why })),
    differs: differs.map(({ key, now, ...at }) => {
      const patch = proposal.changes.find(
        ({ slideId, shapeId }) => slideId === at.slideId && shapeId === at.shapeId,
      )!;
      return {
        ...named(at),
        object: named(at).object!,
        key,
        asked: Object.fromEntries(askedOf(patch))[key],
        now,
      };
    }),
  };
}

const MOST = 5;

/** Under an applied change: what was left out and why, then what PowerPoint set its own way. */
export function OutcomeNotes({ outcome: { left, differs } }: { outcome: EditOutcome }) {
  if (!left.length && !differs.length) return null;
  const at = (slide: number, object = t('页面背景', 'Background')) =>
    t(`第 ${slide} 页 · ${object}`, `Slide ${slide} · ${object}`);
  const why = {
    changed: t('发送后改过', 'changed after you sent'),
    deleted: t('已删除', 'deleted'),
    refused: t('PowerPoint 没有接受', 'PowerPoint didn’t accept it'),
  };
  const names = left
    .slice(0, MOST)
    .map((change) =>
      t(
        `${at(change.slide, change.object)}（${why[change.why]}）`,
        `${at(change.slide, change.object)} (${why[change.why]})`,
      ),
    )
    .join(t('、', ', '));
  const mixed = t('混合样式', 'mixed');
  return (
    <div className="result-checks">
      {left.length > 0 && (
        <p className="result-check result-check--warning" role="status">
          <AlertCircle size={16} />
          <span>
            {t(`没有应用 ${left.length} 项：`, `${left.length} not applied: `)}
            {names}
            {left.length > MOST && t(` 等 ${left.length} 项`, ` and ${left.length - MOST} more`)}
          </span>
        </p>
      )}
      {differs.length > 0 && (
        // Words that came out differently are worth reading at once; a size isn't.
        <details className="edit-adjusted" open={differs.some(({ key }) => key === 'text')}>
          <summary>
            <Info size={16} />
            {t(
              `PowerPoint 调整了 ${differs.length} 处`,
              `PowerPoint adjusted ${differs.length === 1 ? '1 value' : `${differs.length} values`}`,
            )}
          </summary>
          <ul>
            {differs.map(({ slide, object, key, asked, now }) => (
              <li key={`${slide}/${object}/${key}`}>
                {key === 'text'
                  ? t(
                      `${at(slide, object)}：文字与方案不同，请检查`,
                      `${at(slide, object)}: the text isn’t as proposed. Check it.`,
                    )
                  : t(
                      `${at(slide, object)}：${PATCH_LABELS[key]} ${displayValue(now, mixed)}，方案为 ${displayValue(asked, mixed)}`,
                      `${at(slide, object)}: ${PATCH_LABELS[key].toLowerCase()} ${displayValue(now, mixed)}, not ${displayValue(asked, mixed)}`,
                    )}
              </li>
            ))}
          </ul>
          {differs.some(
            ({ key, asked, now }) => key === 'fontSize' && Number(now) < Number(asked),
          ) && (
            <p>
              {t(
                '文字框放不下时，PowerPoint 会自动缩小字号。',
                'PowerPoint shrinks text that doesn’t fit its box.',
              )}
            </p>
          )}
        </details>
      )}
    </div>
  );
}
