import { useEffect, useState } from 'react';
import { t } from '../i18n';
import type { MemoryWorkbook } from '../workbook/memory';
import { shownAs } from '../workbook/numbers';
import { columnName, parseArea } from '../workbook/refs';
import type { CellsRead, Look } from '../workbook/types';

const MOST_ROWS = 60;
const MOST_COLUMNS = 12;

/** The browser demo's workbook, as it is by now: a small sheet to look at. */
export function DemoWorkbook({ book }: { book: MemoryWorkbook }) {
  const [changes, setChanges] = useState(0);
  const [chosen, setChosen] = useState<string>();
  const [open, setOpen] = useState(false);
  useEffect(() => {
    book.onChange = () => {
      setChanges((count) => count + 1);
      setChosen(undefined);
      // What was changed is worth a look.
      setOpen(true);
    };
    return () => {
      book.onChange = undefined;
    };
  }, [book]);
  void changes;
  const { sheets, active, selected } = book.info();
  const sheet = sheets.find(({ name }) => name === (chosen ?? active)) ?? sheets[0];
  const used = sheet.used ? parseArea(sheet.used, sheet.name)! : undefined;
  const rows = Math.min(used?.bottom ?? 0, MOST_ROWS);
  const columns = Math.min(used?.right ?? 0, MOST_COLUMNS);
  const range = `A1:${columnName(Math.max(columns, 1))}${Math.max(rows, 1)}`;
  const [cells, looks] = book.carryOut([
    { do: 'cells', sheet: sheet.name, range },
    { do: 'looks', sheet: sheet.name, range, keys: ['number', 'bold', 'color', 'fill'] },
  ]);
  const { values } = cells as CellsRead;
  const chosenCells = selected.flatMap((own) => parseArea(own, active) ?? []);
  const isSelected = (row: number, column: number) =>
    sheet.name === active &&
    chosenCells.some(
      ({ top, left, bottom, right }) =>
        row >= top && row <= bottom && column >= left && column <= right,
    );
  const lookAt = (row: number, column: number): Look =>
    looks.blocks!.find(({ range: own }) => {
      const { top, left, bottom, right } = parseArea(own, '')!;
      return row >= top && row <= bottom && column >= left && column <= right;
    })?.look ?? {};
  return (
    <details
      className="demo-document demo-workbook"
      open={open}
      onToggle={(event) => setOpen(event.currentTarget.open)}
    >
      <summary>{t('查看示例工作簿', 'The sample workbook')}</summary>
      <div className="demo-workbook__tabs" role="group" aria-label={t('工作表', 'Sheets')}>
        {sheets.map(({ name }) => (
          <button
            key={name}
            type="button"
            aria-pressed={name === sheet.name}
            onClick={() => setChosen(name)}
          >
            {name}
          </button>
        ))}
      </div>
      <div className="demo-workbook__sheet" data-theme="light" tabIndex={0}>
        <table aria-label={sheet.name}>
          <thead>
            <tr>
              <td />
              {Array.from({ length: columns }, (_, c) => (
                <th key={c} scope="col">
                  {columnName(c + 1)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: rows }, (_, r) => (
              <tr key={r}>
                <th scope="row">{r + 1}</th>
                {Array.from({ length: columns }, (_one, c) => {
                  const value = values[r][c];
                  const { number = 'General', bold, color, fill } = lookAt(r + 1, c + 1);
                  return (
                    <td
                      key={c}
                      data-number={typeof value === 'number' ? '' : undefined}
                      data-selected={isSelected(r + 1, c + 1) ? '' : undefined}
                      style={{
                        ...(bold && { fontWeight: 600 }),
                        ...(color && color !== '#000000' && { color }),
                        ...(fill && fill !== 'none' && { background: fill }),
                      }}
                    >
                      {typeof value === 'number' ? shownAs(value, number) : String(value ?? '')}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {sheet.charts.length > 0 && (
        <p className="field-help">
          {t('图表：', 'Charts: ')}
          {sheet.charts.map(({ title, name }) => title || name).join(t('、', ', '))}
        </p>
      )}
    </details>
  );
}
