/** A rectangle of cells, by rows and columns from 0. */
export interface Block<T> {
  top: number;
  left: number;
  bottom: number;
  right: number;
  value: T;
}
/** Cuts cells into rectangles whose cells all have the same. */
export function blocksOf<T>(
  rows: number,
  columns: number,
  valueAt: (row: number, column: number) => T,
  same: (one: T, other: T) => boolean = Object.is,
): Block<T>[] {
  const done: Block<T>[] = [];
  let open: Block<T>[] = [];
  for (let row = 0; row < rows; row++) {
    const next: Block<T>[] = [];
    for (let left = 0; left < columns;) {
      const value = valueAt(row, left);
      let right = left;
      while (right + 1 < columns && same(valueAt(row, right + 1), value)) right++;
      const above = open.find((one) => one.left === left && one.right === right);
      if (above && same(above.value, value)) {
        above.bottom = row;
        next.push(above);
      } else next.push({ top: row, left, bottom: row, right, value });
      left = right + 1;
    }
    done.push(...open.filter((one) => !next.includes(one)));
    open = next;
  }
  return [...done, ...open].sort((a, b) => a.top - b.top || a.left - b.left);
}
