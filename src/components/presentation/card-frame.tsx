import type { ReactNode } from 'react';
import { InsertBar, type InsertBarProps } from './InsertBar';

/** What a deck, slide change or chart puts in the card around it. */
export interface CardParts {
  /** The header's words, in place of the card's title: a deck's own title. */
  heading?: ReactNode;
  /** Tools at the end of the header, such as 设计. */
  tools?: ReactNode;
  /** The main action and what goes with it, for the footer. */
  bar?: InsertBarProps;
  /** There is nothing to show yet: a first run that waits or fails is the whole card. */
  empty?: boolean;
  children?: ReactNode;
}

/** Puts a component's parts in its card. The thread passes one that knows the card's state. */
export type CardFrame = (parts: CardParts) => ReactNode;

/** The parts one after another, for a card shown outside the thread. */
export const plainFrame: CardFrame = ({ heading, tools, bar, children }) => (
  <>
    {heading}
    {tools}
    {children}
    {bar && <InsertBar {...bar} />}
  </>
);
