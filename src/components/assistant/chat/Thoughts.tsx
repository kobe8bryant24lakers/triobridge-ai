import { useId, useState } from 'react';
import { duration, t } from '../../../i18n';
import { ChevronRight } from '../../../ui/icons';

/** A step of the thought process: a line, and under it what the model thought. */
export interface Thought {
  text: string;
  thought?: string;
  seconds?: number;
}

/**
 * How an answer came about: what was read, thought, checked and made. It is open while that goes
 * on and folds into one line afterwards, unless the person opened or closed it.
 */
export function Thoughts({ steps, running }: { steps: Thought[]; running: boolean }) {
  const id = useId();
  const [chosen, setChosen] = useState<boolean>();
  if (!steps.length) return null;
  const open = chosen ?? running;
  const seconds = steps.reduce((sum, step) => sum + (step.seconds ?? 0), 0);
  const name = t('思考过程', 'Thought process');
  return (
    <div className="chat-thoughts">
      <button
        type="button"
        className="chat-thoughts__head"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        onClick={() => setChosen(!open)}
      >
        <ChevronRight size={16} />
        {name}
        {!running && seconds > 0 && ` · ${duration(seconds)}`}
      </button>
      {open && (
        <ol id={id} className="chat-thoughts__steps" aria-label={name}>
          {steps.map(({ text, thought }, i) => (
            <li key={i}>
              {text}
              {thought && <p>{thought}</p>}
            </li>
          ))}
        </ol>
      )}
    </div>
  );
}
