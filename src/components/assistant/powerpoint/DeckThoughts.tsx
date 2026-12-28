import { useId, useState } from 'react';
import type { Step } from '../../../agent/deck/turn';
import { stepText } from '../../../agent/deck/wording';
import { duration, t } from '../../../i18n';
import { ChevronRight } from '../../../ui/icons';

/**
 * How an answer came about: what was read, thought, checked and made. It is open while that goes
 * on and folds into one line afterwards, unless the person opened or closed it.
 */
export function DeckThoughts({ steps, running }: { steps: Step[]; running: boolean }) {
  const id = useId();
  const [chosen, setChosen] = useState<boolean>();
  if (!steps.length) return null;
  const open = chosen ?? running;
  const seconds = steps.reduce((sum, step) => sum + ('seconds' in step ? step.seconds : 0), 0);
  const name = t('思考过程', 'Thought process');
  return (
    <div className="deck-thoughts">
      <button
        type="button"
        className="deck-thoughts__head"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        onClick={() => setChosen(!open)}
      >
        <ChevronRight size={16} />
        {name}
        {!running && seconds > 0 && ` · ${duration(seconds)}`}
      </button>
      {open && (
        <ol id={id} className="deck-thoughts__steps" aria-label={name}>
          {steps.map((step, i) => (
            <li key={i}>
              {stepText(step)}
              {step.kind === 'thought' && step.text && <p>{step.text}</p>}
            </li>
          ))}
        </ol>
      )}
    </div>
  );
}
