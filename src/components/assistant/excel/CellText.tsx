import { useMemo } from 'react';
import { wordMarkdownHtml } from '../../../../offline/app/word-markdown.mjs';
import type { NamedCells } from '../../../agent/book/map';
import { t } from '../../../i18n';
import type { Area } from '../../../workbook/refs';

const escaped = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** An answer in which the cells it names can be pressed. Those in formulas are left alone. */
function withCells(html: string, cellsIn: (words: string) => NamedCells[]): [string, Area[]] {
  const page = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const areas: Area[] = [];
  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const words = node.textContent ?? '';
      const found = cellsIn(words);
      if (!found.length) return;
      const parts = page.createDocumentFragment();
      let from = 0;
      for (const { at, text, area } of found) {
        parts.append(words.slice(from, at));
        const button = page.createElement('button');
        button.type = 'button';
        button.className = 'chat-answer__cell';
        button.title = t('选中这些单元格', 'Select these cells');
        button.dataset.cells = String(areas.push(area) - 1);
        button.textContent = text;
        parts.append(button);
        from = at + text.length;
      }
      parts.append(words.slice(from));
      node.parentNode!.replaceChild(parts, node);
      return;
    }
    if (/^(?:CODE|PRE|A)$/.test((node as Element).tagName ?? '')) return;
    [...node.childNodes].forEach(walk);
  };
  walk(page.body);
  return [page.body.innerHTML, areas];
}

export function CellText({
  text,
  className = '',
  cellsIn,
  onGoTo,
}: {
  text: string;
  className?: string;
  /** The cells that words name, and where. */
  cellsIn: (words: string) => NamedCells[];
  onGoTo: (area: Area) => void;
}) {
  const [html, areas, rich] = useMemo(() => {
    // Only the Word converter's allowlisted markup gets in, or plain text.
    const own = wordMarkdownHtml(text);
    return [...withCells(own || escaped(text), cellsIn), Boolean(own)] as const;
    // What the cells are is known when the answer is there, and stays.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [text]);
  const Block = rich ? 'div' : 'pre';
  return (
    <Block
      className={rich ? `word-rich-text ${className}` : className}
      onClick={(event) => {
        const { cells } = (event.target as HTMLElement).dataset;
        if (cells !== undefined) onGoTo(areas[Number(cells)]);
      }}
      dangerouslySetInnerHTML={{ __html: html }}
    />
  );
}
