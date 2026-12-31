import type { HostBridge, HostKind } from '../../src/core/types';
import { createDemoBridge } from '../../src/office/demo';

/** An app that can't have its whole file read, such as an Excel before 2019: it has single actions. */
export const olderBridge = (
  host: HostKind,
  onWrite: (text: string) => void = () => undefined,
): HostBridge => ({ ...createDemoBridge(host, onWrite), workbook: undefined });
export const olderExcel = (onWrite?: (text: string) => void) => olderBridge('excel', onWrite);
