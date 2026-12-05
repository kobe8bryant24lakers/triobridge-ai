import { Fragment, useRef, useState, type KeyboardEvent } from 'react';
import type { Markup, MarkupChange } from '../../core/markup';
import { t } from '../../i18n';
import { cx } from '../../ui/cx';
import { MenuList } from '../../ui/MenuList';

export interface MarkupViewProps {
  markup: Markup;
  rejected: ReadonlySet<number>;
  onDecide: (id: number, accept: boolean) => void;
}

/**
 * A rewrite shown as tracked changes against the read text: deletions struck
 * through, insertions underlined. Each change opens Accept / Reject from a click,
 * Enter or Space; every change starts accepted.
 */
export function MarkupView({ markup, rejected, onDecide }: MarkupViewProps) {
  const container = useRef<HTMLDivElement>(null);
  const anchors = useRef(new Map<number, HTMLElement>());
  const [open, setOpen] = useState<{ id: number; left: number; top: number }>();
  const total = markup.changes.length;

  function openMenu(id: number) {
    const anchor = anchors.current.get(id);
    const box = container.current?.getBoundingClientRect();
    const first = anchor?.getClientRects()[0] ?? anchor?.getBoundingClientRect();
    setOpen({
      id,
      left: first && box ? Math.max(0, first.left - box.left) : 0,
      top: first && box ? first.bottom - box.top + 4 : 0,
    });
  }

  function onKeyDown(event: KeyboardEvent<HTMLElement>, id: number) {
    if (event.key !== 'Enter' && event.key !== ' ') return;
    event.preventDefault();
    openMenu(id);
  }

  function renderChange(change: MarkupChange) {
    const isRejected = rejected.has(change.id);
    return (
      <span
        key={`change-${change.id}`}
        ref={(element) => {
          if (element) anchors.current.set(change.id, element);
          else anchors.current.delete(change.id);
        }}
        role="button"
        tabIndex={0}
        aria-haspopup="menu"
        aria-expanded={open?.id === change.id}
        className={cx('markup-change', isRejected && 'markup-change--rejected')}
        onClick={() => openMenu(change.id)}
        onKeyDown={(event) => onKeyDown(event, change.id)}
      >
        {isRejected ? (
          <>
            {change.removed || <span className="markup-change__marker" aria-hidden="true" />}
            <span className="sr-only">{t('（已拒绝）', ' (rejected)')}</span>
          </>
        ) : (
          <>
            {change.removed && (
              <del>
                <span className="sr-only">{t('删除：', 'deleted: ')}</span>
                {change.removed}
              </del>
            )}
            {change.added && (
              <ins>
                <span className="sr-only">{t('插入：', 'inserted: ')}</span>
                {change.added}
              </ins>
            )}
          </>
        )}
      </span>
    );
  }

  return (
    <div ref={container} className="markup-view">
      <p className="markup-text">
        {markup.parts.map((part, index) =>
          part.kind === 'same' ? (
            <Fragment key={`same-${index}`}>{part.text}</Fragment>
          ) : (
            renderChange(part.change)
          ),
        )}
      </p>
      {open && (
        <MenuList
          className="markup-menu"
          style={{ left: open.left, top: open.top }}
          label={t(`修改 ${open.id + 1}/${total}`, `Change ${open.id + 1} of ${total}`)}
          initialFocus="checked"
          containers={[{ current: anchors.current.get(open.id) ?? null }]}
          entries={[
            {
              kind: 'radio',
              id: 'accept',
              label: t('接受', 'Accept'),
              checked: !rejected.has(open.id),
              onSelect: () => onDecide(open.id, true),
            },
            {
              kind: 'radio',
              id: 'reject',
              label: t('拒绝', 'Reject'),
              checked: rejected.has(open.id),
              onSelect: () => onDecide(open.id, false),
            },
          ]}
          onClose={(returnFocus) => {
            const id = open.id;
            setOpen(undefined);
            if (returnFocus) anchors.current.get(id)?.focus();
          }}
        />
      )}
    </div>
  );
}
