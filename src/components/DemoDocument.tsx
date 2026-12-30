import { useEffect, useRef, useState } from 'react';
import type { MemoryDocument, Shown } from '../document/memory';
import { t } from '../i18n';

/** A paragraph of the sample document, with its tracked changes. Its headings aren't this page's. */
function Paragraph({ one, selected }: { one: Shown; selected: boolean }) {
  const { key, level, sign, depth = 0, mark, runs } = one;
  return (
    <p
      className="demo-page__paragraph"
      data-style={level ? 'heading' : key}
      data-level={level}
      data-mark={mark}
      data-selected={selected ? '' : undefined}
      style={sign ? { paddingInlineStart: `${(depth + 1) * 18}px` } : undefined}
    >
      {sign && <span className="demo-page__sign">{sign}</span>}
      {runs.map(({ text, look, mark: own }, i) => {
        const style = {
          ...(look.bold !== undefined && { fontWeight: look.bold ? 600 : 400 }),
          ...(look.italic && { fontStyle: 'italic' }),
          ...(look.color && look.color !== '#000000' && { color: look.color }),
          ...(look.highlight && look.highlight !== 'none' && { background: look.highlight }),
        };
        if (own === 'deleted') return <del key={i}>{text}</del>;
        if (own === 'added')
          return (
            <ins key={i} style={style}>
              {text}
            </ins>
          );
        return (
          <span key={i} style={style}>
            {text}
          </span>
        );
      })}
    </p>
  );
}

/** The browser demo's document, as it is by now, with what was changed marked as Word marks it. */
export function DemoDocument({ doc }: { doc: MemoryDocument }) {
  const [changes, setChanges] = useState(0);
  const [open, setOpen] = useState(false);
  const page = useRef<HTMLDivElement>(null);
  useEffect(
    () =>
      doc.subscribe(() => {
        setChanges((count) => count + 1);
        // What was changed, or is to be shown, is worth a look.
        setOpen(true);
      }),
    [doc],
  );
  useEffect(() => {
    if (!changes || !page.current) return;
    // The place that was asked for, within the page and not by moving the pane.
    const at = page.current.querySelector<HTMLElement>('[data-selected]');
    if (at) page.current.scrollTop = at.offsetTop - page.current.offsetTop - 24;
  }, [changes]);
  const { selected } = doc;
  const isRange =
    selected &&
    (selected.from.at !== selected.to.at || selected.from.offset !== selected.to.offset);
  const isSelected = (at?: number) =>
    Boolean(isRange && at && at >= selected.from.at && at <= selected.to.at);
  return (
    <details
      className="demo-document demo-page"
      open={open}
      onToggle={(event) => setOpen(event.currentTarget.open)}
    >
      <summary>{t('查看示例文档', 'The sample document')}</summary>
      <div
        ref={page}
        className="demo-page__sheet"
        data-theme="light"
        tabIndex={0}
        role="group"
        aria-label={doc.name}
      >
        {doc.view().map((node, i) =>
          'rows' in node ? (
            <table key={i}>
              <tbody>
                {node.rows.map(({ cells, mark }, r) => (
                  <tr key={r} data-mark={mark}>
                    {cells.map((paragraphs, c) => (
                      <td key={c}>
                        {paragraphs.map((one, p) => (
                          <Paragraph key={p} one={one} selected={isSelected(one.at)} />
                        ))}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          ) : (
            <Paragraph key={i} one={node} selected={isSelected(node.at)} />
          ),
        )}
      </div>
    </details>
  );
}
