import { useEffect, useState } from 'react';
import { t } from '../../i18n';
import { Mark } from '../../ui/Mark';

/** What is under way, and for a request, the model it waits for. */
export interface WaitingInfo {
  label: string;
  model?: string;
}

/** From here on a wait says that it can take this long. */
const LONG_WAIT = 20;

function elapsed(seconds: number): string {
  const minutes = Math.floor(seconds / 60);
  if (!minutes) return t(`${seconds} 秒`, `${seconds}s`);
  return t(`${minutes} 分 ${seconds % 60} 秒`, `${minutes}m ${seconds % 60}s`);
}

/**
 * Something under way: the mark drawing itself, what it is, and how long it has been. The
 * seconds are for the eye: a screen reader hears what is happening once, not every second.
 */
export function Waiting({
  label,
  model,
  lines,
}: WaitingInfo & {
  /** Grey lines where the result will be, while there is nothing else on the card. */
  lines?: boolean;
}) {
  const [seconds, setSeconds] = useState(0);
  useEffect(() => {
    const started = Date.now();
    const timer = setInterval(() => setSeconds(Math.floor((Date.now() - started) / 1000)), 1000);
    return () => clearInterval(timer);
  }, []);
  return (
    <div className="waiting">
      <div role="status" className="waiting__row">
        <Mark size={24} drawing />
        <span className="waiting__label">{label}</span>
        <span className="waiting__meta">
          {model && (
            <span className="waiting__model" title={model}>
              {model}
            </span>
          )}
          {seconds > 0 && (
            <span className="waiting__time" aria-hidden="true">
              {model && ' · '}
              {elapsed(seconds)}
            </span>
          )}
        </span>
      </div>
      {model && seconds >= LONG_WAIT && (
        <p className="waiting__hint">
          {t(
            '还在等模型。先思考再回答的模型，可能需要一两分钟。',
            'Still waiting for the model. One that thinks before it answers can take a minute or two.',
          )}
        </p>
      )}
      {lines && (
        <div className="waiting__lines" aria-hidden="true">
          <span />
          <span />
          <span />
          <span />
        </div>
      )}
    </div>
  );
}
