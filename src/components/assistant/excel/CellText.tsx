import type { NamedCells } from '../../../agent/book/map';
import { t } from '../../../i18n';
import type { Area } from '../../../workbook/refs';
import { PlacedText } from '../chat/PlacedText';

/** An answer about a workbook, in which the cells it names can be pressed. */
export function CellText({
  cellsIn,
  ...rest
}: {
  text: string;
  className?: string;
  /** The cells that words name, and where. */
  cellsIn: (words: string) => NamedCells[];
  onGoTo: (area: Area) => void;
}) {
  return (
    <PlacedText
      {...rest}
      title={t('选中这些单元格', 'Select these cells')}
      placesIn={(words) => cellsIn(words).map(({ at, text, area }) => ({ at, text, place: area }))}
    />
  );
}
