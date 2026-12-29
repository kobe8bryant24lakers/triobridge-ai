import { Grid } from '../../workbook/grid';
import { draftOf, type MemoryWorkbook } from '../../workbook/memory';
import { blocksOn, type BlockInfo } from '../../workbook/profile';
import { addressOf, parseArea, type Shift } from '../../workbook/refs';
import { shiftOf } from '../../workbook/steps';
import type { CellsRead, Reply, Step } from '../../workbook/types';
import type { BookRead } from './read';

/** A map whose entries are made when somebody asks for them. */
class Lazy<T> extends Map<string, T> {
  constructor(
    private readonly names: string[],
    private readonly make: (name: string) => T,
  ) {
    super();
  }
  override get size() {
    return this.names.length;
  }
  override has(name: string) {
    return this.names.includes(name);
  }
  override get(name: string): T | undefined {
    if (!super.has(name) && this.has(name)) super.set(name, this.make(name));
    return super.get(name);
  }
  private all(): [string, T][] {
    return this.names.map((name) => [name, this.get(name)!]);
  }
  override keys() {
    return this.names.values();
  }
  override values() {
    return this.all()
      .map(([, value]) => value)
      .values();
  }
  override entries() {
    return this.all().values();
  }
  override [Symbol.iterator]() {
    return this.entries();
  }
  override forEach(tell: (value: T, name: string, map: Map<string, T>) => void) {
    this.all().forEach(([name, value]) => tell(value, name, this));
  }
}

interface Known {
  version: number;
  grid: Grid;
  blocks?: BlockInfo[];
}
/**
 * The workbook while the changes of an answer are worked out: each sees what those before it have
 * made, and formulas show what they will give.
 */
export class Draft {
  private readonly book: MemoryWorkbook;
  private readonly known = new Map<string, Known>();
  /** The workbook as it is by now. */
  read: BookRead;
  /** What has come and gone since the model saw the workbook: it names cells by their places then. */
  readonly shifts: Shift[];

  constructor(read: BookRead, shifts: Shift[] = []) {
    this.book = draftOf(read.info, read.grids);
    this.read = read;
    this.shifts = [...shifts];
    for (const [name, grid] of read.grids)
      this.known.set(name, { version: 0, grid, blocks: read.blocks.get(name) });
  }

  /** Makes a change, or reads something. It throws what Excel couldn’t do. */
  make(steps: Step[]): Reply[] {
    const replies = this.book.carryOut(steps);
    this.shifts.push(...steps.flatMap((step) => shiftOf(step) ?? []));
    const info = this.book.info();
    const { unread } = this.read;
    const names = info.sheets.map(({ name }) => name).filter((name) => !unread.includes(name));
    this.read = {
      ...this.read,
      info,
      grids: new Lazy(names, (name) => this.sheet(name).grid),
      blocks: new Lazy(names, (name) => {
        const own = this.sheet(name);
        return (own.blocks ??= blocksOn(
          own.grid,
          info.sheets.find((sheet) => sheet.name === name)!,
        ));
      }),
    };
    return replies;
  }
  private sheet(name: string): Known {
    const version = this.book.versionOf(name);
    const before = this.known.get(name);
    if (before?.version === version) return before;
    const now: Known = { version, grid: this.gridOf(name) };
    this.known.set(name, now);
    return now;
  }
  private gridOf(name: string): Grid {
    const { used } = this.book.info().sheets.find((sheet) => sheet.name === name)!;
    if (!used) return Grid.empty(name);
    const all = parseArea(used, name)!;
    // Of a long sheet only the first rows may have been read.
    const { known } = this.book.sheets.find((sheet) => sheet.name === name)!;
    const area = { ...all, bottom: Math.max(all.top, Math.min(all.bottom, known)) };
    const step: Step = { do: 'cells', sheet: name, range: addressOf(area, false) };
    return new Grid(area, this.book.carryOut([step])[0] as CellsRead);
  }
}
