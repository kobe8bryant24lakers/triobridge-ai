import { t } from '../i18n';
import { Info } from '../ui/icons';
import { leftNote, type Redesign, type RedesignCheck } from '../presentation/redesign';
import { figureList, figureNotes } from './workbench/figure-notes';

/** Under slides made again: what became of the original's figures, and what wasn't carried over. */
export function RedesignNotes({ check, left }: { check: RedesignCheck; left: Redesign['left'] }) {
  const behind = leftNote(left);
  return (
    <div className="redesign-notes">
      {figureNotes(check, true)}
      {check.inNotes.length > 0 && (
        <p className="result-check" role="status">
          <Info size={16} />
          {t(
            `只在备注里：${figureList(check.inNotes)}`,
            `Only in the notes: ${figureList(check.inNotes)}`,
          )}
        </p>
      )}
      {behind && (
        <p className="result-check" role="status">
          <Info size={16} />
          {behind}
        </p>
      )}
    </div>
  );
}
