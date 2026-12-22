import { useEffect, useId, useLayoutEffect, useRef, type ReactNode } from 'react';
import { t } from '../../i18n';
import { MODEL_PRESETS } from '../../core/model-presets';
import { Button } from '../../ui/Button';
import { cx } from '../../ui/cx';

/** A row of the list: a service's name, and its address or what it asks for. */
function services(): { id: string; name: string; note: string }[] {
  return [
    ...MODEL_PRESETS.map(({ id, name, host }) => ({ id, name, note: host })),
    {
      id: 'local',
      name: t('本机模型', 'Local model'),
      note: t('Ollama、LM Studio 等', 'Ollama, LM Studio…'),
    },
    {
      id: 'custom',
      name: t('其他兼容服务', 'Another service'),
      note: t('填写地址和模型 ID', 'Address and model ID'),
    },
  ];
}

export interface ServiceListProps {
  /** The service chosen; '' before one is. */
  value: string;
  /** A saved model's own row, alone: its address, and 换一家 for the others. */
  own?: { address: string; onChange: () => void };
  /** The list has just opened from that row: the keyboard goes on from the service in use. */
  focusChosen: boolean;
  disabled: boolean;
  /** `pointed` is true for a mouse or a finger, which go on to the first field. */
  onChoose: (id: string, pointed: boolean) => void;
  /** What the chosen service needs, under its row. */
  children: ReactNode;
}

/** The model services, one 44px row each. The chosen one opens under its row. */
export function ServiceList({
  value,
  own,
  focusChosen,
  disabled,
  onChoose,
  children,
}: ServiceListProps) {
  const id = useId();
  const chosen = useRef<HTMLInputElement>(null);
  const pointed = useRef(false);
  // The part that closes may be above the row just chosen: the row keeps its place on screen.
  const place = useRef<{ row: HTMLElement; top: number }>(undefined);
  useLayoutEffect(() => {
    if (!place.current) return;
    const { row, top } = place.current;
    place.current = undefined;
    const by = row.getBoundingClientRect().top - top;
    if (by) window.scrollBy({ top: by });
  }, [value]);
  useEffect(() => {
    if (focusChosen) chosen.current?.focus();
  }, [focusChosen]);
  return (
    <div
      className={cx('service-list', own && 'service-list--own')}
      role={own ? undefined : 'radiogroup'}
      aria-label={own ? undefined : t('模型服务', 'Model service')}
    >
      {services()
        .filter((service) => !own || service.id === value)
        .map((service) => {
          const open = service.id === value;
          return (
            // The open part stays where it is when the list folds to one row, so the focus does.
            <div key={service.id} className={cx('service', open && 'service--open')}>
              {own ? (
                <div className="service-row">
                  <span className="service-row__name">{service.name}</span>
                  <span className="service-row__note">{own.address}</span>
                  <Button
                    variant="subtle"
                    size="compact"
                    className="service-row__change"
                    aria-label={t('换一家', 'Change service')}
                    disabled={disabled}
                    onClick={own.onChange}
                  >
                    {t('换一家', 'Change')}
                  </Button>
                </div>
              ) : (
                <label
                  className="service-row"
                  onMouseDown={() => {
                    pointed.current = true;
                  }}
                >
                  <input
                    ref={open ? chosen : undefined}
                    type="radio"
                    name={`${id}-service`}
                    value={service.id}
                    checked={open}
                    disabled={disabled}
                    aria-labelledby={`${id}-${service.id}-name`}
                    aria-describedby={`${id}-${service.id}-note`}
                    onKeyDown={() => {
                      pointed.current = false;
                    }}
                    onChange={(event) => {
                      const row = event.currentTarget.closest('label')!;
                      place.current = { row, top: row.getBoundingClientRect().top };
                      onChoose(service.id, pointed.current);
                      pointed.current = false;
                    }}
                  />
                  <span id={`${id}-${service.id}-name`} className="service-row__name">
                    {service.name}
                  </span>
                  <span id={`${id}-${service.id}-note`} className="service-row__note">
                    {service.note}
                  </span>
                </label>
              )}
              {open && <div className="service-panel">{children}</div>}
            </div>
          );
        })}
    </div>
  );
}
