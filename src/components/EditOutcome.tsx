import { t } from '../i18n';
import { askedOf, shapeOf } from '../presentation/apply-check';
import { PATCH_LABELS } from '../presentation/editing';
import type { Omitted } from '../presentation/edit-reading';
import type {
  AppliedEdit,
  EditProposal,
  LeftChange,
  PresentationSnapshot,
} from '../presentation/types';
import { AlertCircle, Info } from '../ui/icons';

const WORDS: Record<string, () => string> = {
  Left: () => t('左对齐', 'Left'),
  Center: () => t('居中', 'Center'),
  Right: () => t('右对齐', 'Right'),
  // No fill, or no outline.
  none: () => t('无', 'None'),
};

/** A value in the list of changes, or `empty` for one that is mixed, missing or cleared. */
export function displayValue(value: unknown, empty: string) {
  if (typeof value === 'number')
    return t(`${Number(value.toFixed(2))} 磅`, `${Number(value.toFixed(2))} pt`);
  if (typeof value === 'boolean') return value ? t('是', 'Yes') : t('否', 'No');
  if (value === null || value === undefined || value === '') return empty;
  return WORDS[String(value)]?.() ?? String(value);
}

/** The same with its color beside it, for a color. */
export function ChangeValue({ value, empty }: { value: unknown; empty: string }) {
  return (
    <>
      {typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) && (
        <i className="change-swatch" style={{ backgroundColor: value }} aria-hidden="true" />
      )}
      {displayValue(value, empty)}
    </>
  );
}

/** Where a change was: the slide, when several were read, and the object, unless it is the slide's
    background. */
interface Place {
  slide?: number;
  object?: string;
}
/** What an Apply didn't do as asked, with the names the list of changes gave each object. */
export interface EditOutcome {
  left: (Place & { why: LeftChange['why'] })[];
  differs: (Place & { key: string; asked: unknown; now: unknown })[];
}

export function editOutcome(
  snapshot: PresentationSnapshot,
  proposal: EditProposal,
  { left, differs }: AppliedEdit,
): EditOutcome {
  const named = (at: { slideId: string; shapeId?: string }): Place => ({
    slide:
      snapshot.slides.length > 1
        ? snapshot.slides.find(({ id }) => id === at.slideId)!.index + 1
        : undefined,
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
        key,
        asked: Object.fromEntries(askedOf(patch))[key],
        now,
      };
    }),
  };
}

/** Over the changes of a proposal: what the reply asked for that can't be made, and why. */
export function OmittedNotes({
  omitted,
  snapshot,
}: {
  omitted: Omitted[];
  snapshot: PresentationSnapshot;
}) {
  if (!omitted.length) return null;
  const at = ({ slideId, shapeId }: Omitted) => {
    const slide = snapshot.slides.find(({ id }) => id === slideId);
    const object = slide?.shapes.find(({ id }) => id === shapeId);
    return [
      slide &&
        (snapshot.slides.length > 1 || !object) &&
        t(`第 ${slide.index + 1} 页`, `Slide ${slide.index + 1}`),
      object?.name,
    ]
      .filter(Boolean)
      .join(' · ');
  };
  return (
    <details className="edit-adjusted">
      <summary>
        <Info size={16} />
        {t(
          `有 ${omitted.length} 项改动做不到，已略过`,
          omitted.length === 1
            ? '1 change can’t be made and was left out'
            : `${omitted.length} changes can’t be made and were left out`,
        )}
      </summary>
      <ul>
        {omitted.map((change, i) => (
          <li key={i}>
            {at(change) && `${at(change)}${t('：', ': ')}`}
            {change.why}
          </li>
        ))}
      </ul>
    </details>
  );
}

const MOST = 5;

/** Under an applied change: what was left out and why, then what PowerPoint set its own way. */
export function OutcomeNotes({ outcome: { left, differs } }: { outcome: EditOutcome }) {
  if (!left.length && !differs.length) return null;
  const at = ({ slide, object = t('页面背景', 'Background') }: Place) =>
    slide ? t(`第 ${slide} 页 · ${object}`, `Slide ${slide} · ${object}`) : object;
  const why = {
    changed: t('发送后改过', 'changed after you sent'),
    deleted: t('已删除', 'deleted'),
    refused: t('PowerPoint 没有接受', 'PowerPoint didn’t accept it'),
  };
  const names = left
    .slice(0, MOST)
    .map((change) => t(`${at(change)}（${why[change.why]}）`, `${at(change)} (${why[change.why]})`))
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
            {differs.map(({ key, asked, now, ...place }, i) => (
              <li key={i}>
                {key === 'text'
                  ? t(
                      `${at(place)}：文字与方案不同，请检查`,
                      `${at(place)}: the text isn’t as proposed. Check it.`,
                    )
                  : t(
                      `${at(place)}：${PATCH_LABELS[key]} ${displayValue(now, mixed)}，方案为 ${displayValue(asked, mixed)}`,
                      `${at(place)}: ${PATCH_LABELS[key].toLowerCase()} ${displayValue(now, mixed)}, not ${displayValue(asked, mixed)}`,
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
