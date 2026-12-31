/** A step of the thought process: a line, and under it what the model thought. */
export interface Thought {
  text: string;
  thought?: string;
  seconds?: number;
}
/** One line of what a turn does or did. */
export interface ShownLine<More = unknown, Place = unknown> {
  /** The changes it stands for. */
  ids: string[];
  text: string;
  /** What is to be seen of it, under the line. */
  more?: More;
  /** Its place in the file, where there is one to go to. */
  place?: Place;
}
/** What an answer shows, as plain data: the page is drawn from it, and it can be kept. */
export interface Shown<More = unknown, Place = unknown> {
  thoughts: Thought[];
  /** Its words, and those of the parts before it. */
  say: string;
  earlier: string[];
  /** What was done, part by part. */
  done: ShownLine<More, Place>[][];
  /** What isn't as it was asked for, or doesn't look right. */
  notes: string[];
  /** Changes that wait for the person: those that aren't ticked, and why it asks. */
  proposal?: { lines: ShownLine<More, Place>[]; left: string[]; why?: string };
  /** The person turned the changes down. */
  discarded?: boolean;
  /** The tracked changes were taken over, or the changes taken back, in words. */
  accepted?: string;
  undone?: string;
}
