/** The session behind a window or a pane (office-session.mjs), as far as the tests need it. */
export function createOfficeSession(
  host: string,
  root: string,
  options?: { run?: (root: string, request: any) => Promise<unknown> },
): {
  invoke(
    action: string,
    data?: unknown,
  ): Promise<{ ok: boolean; value?: unknown; message?: string }>;
  close(): void;
};
