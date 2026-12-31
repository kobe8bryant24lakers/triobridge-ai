/** Where the conversations of this account are kept. */
export function conversationsDirectory(platform?: string): string;
/** The place of a file in one form, or nothing for one that was never saved. */
export function placeOf(raw: unknown, volume?: (name: string) => string): string;
/** Answers what the page asks for (src/core/kept.ts). */
export function createConversationStore(options?: {
  directory?: string;
  now?: () => number;
  most?: number;
  days?: number;
}): (action: string, data?: object) => Promise<unknown>;
