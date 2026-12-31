# Conversations that are kept, and requests that can be saved

Step 5, the last one, of [the assistant for the whole file](2026-12-27-whole-file-assistant-design.md), after [PowerPoint](2026-12-27-powerpoint-chat-design.md), [Excel](2026-12-28-excel-chat-design.md) and [Word](2026-12-30-word-chat-design.md).

**Status: approved on 2026-12-31 ("go"). Merging and releasing wait for a word.**

## Why

A conversation is gone when the pane is closed, when Office quits, and when the app updates itself, which it says today. The next day nobody knows any more what "the second version" was, and the assistant asks again. Requests that come every week, such as the monthly report's cleanup, are typed anew each time.

## Acceptance

1. A file that is opened again within a week shows its last conversation, and the assistant knows it: "shorter" works a day later. An update of the app keeps it too. After a week the pane begins with its starters, and the conversation is in the list.
2. **Earlier conversations** is a page beside Settings and the guide. It lists those of this app, the ones about the open file first, each with its first words, the file, the day and the number of requests, and can be searched. A click brings one back, to be read and gone on with.
3. **New conversation** begins another one. The old one stays in the list.
4. On the same page one conversation, or all of them, can be deleted, and keeping can be turned off. Then nothing new is written, and what is there goes on request.
5. **Nothing leaves the computer.** What is kept is sent to nobody. As now, a request takes along the latest turns of its own conversation, and says so.
6. A request can be saved with a star under it. Saved ones are offered among the starters, where a click sends them, and in "+", which puts them into the box. On the page they can be named, changed and deleted. One with a blank, "Sum up … by department", waits in the box to be filled in.
7. The separate window and the pane show the same conversations and saved requests.
8. The demo on the website keeps nothing.

## Approaches

- **A. On this computer, in a folder beside that of the models (chosen).** Readable for this account only, the same for window and pane, and gone with one click. It doesn't go along to another computer.
- **B. In the document.** It would go along with the file, also to everybody who gets it by mail. Requests and answers say more than most people want to pass on.
- **C. In the storage of the browser.** Quick to build, but the window and the pane each have their own, it is small, and the system may clear it.

## What is kept

One file for each conversation, `conversations/<id>.jsonl`. Its first line says what the list needs, and each further line is a request with its answer, so the list doesn't have to read them all:

- the app, the name and the place of the file, when it began and when it was last used
- for each request: the words, the answer, the thought process, the changes with their old and new words as the answer lists them, whether they were applied, accepted or taken back, and how many files went along
- of the tools in "+", such as a deck or a report: the words, what became of the card, and its text

Not kept: the text of the document beyond what is quoted there, attached files, pictures, keys.

A line goes by its own number, not by its place: a window and a pane on the same document can go on with one conversation, and neither writes over the other. What was said stays in the language it was said in.

The newest 200 conversations are kept, for 90 days since they were last used. What is older goes by itself. The first time something is kept, one line above the box says so, with a way to the setting.

**Which file it is** is told by its place, never by its contents. The pane knows it from Office; the separate window learns it with the first request, and asks for it when it opens only if it has done so before, since macOS asks the person about that. A document that was never saved has no place, so its conversation is only in the list, until it is saved and used once more. After a file is moved or renamed its conversations are still in the list, and going on with one from there ties it to the open file.

## What comes back, and what doesn't

- The model gets the earlier turns as it does now: the latest ten within 16,000 characters.
- **Changes from before can't be taken back with Undo after a restart.** What they changed is known by numbers that Office gives anew each time. The answer says so. In Word tracked changes can still be rejected one by one, and Office's own history is not touched. Asked in words, "undo that", the assistant says the same without asking the model, which would make something up; and the model is told which changes are from an earlier session.
- Asked what was said on another day, whether it is kept or where it goes, the assistant tells what the app knows of itself (`src/agent/shared/about.ts`). That stands beside such a question: small models looked for the answer in the document.
- Proposed changes that weren't applied are shown, but have to be asked for again: the document may have changed since. "Yes" does that.

## Where the code goes

- `scripts/conversation-store.mjs`: reads, writes, lists and deletes, with the rules of the models' store: a private folder, files written beside the old one and then put in its place. Used by the pane's service and by the window's worker, under the same guard as the models and updates, as an area of its own (`kept`), which both native windows know by its actions.
- `src/core/kept.ts`: what a kept conversation is, and how the page asks for it.
- What an answer shows becomes plain data first (`shown.ts` of each app), which the answer on the page is made from. The same data is what is kept, so a kept answer looks like the one it was.
- Later turns only need what a turn tells about itself already (`past()`). A kept one gives that, and can't change anything.
- `src/components/HistoryPage.tsx`, and saved requests in the starters, in "+" and under a sent message.

## Order

One pull request: the store with its tests, the way to it in the pane and both windows, which file is open, answers as plain data, conversations written down and brought back, the page, saved requests, then the docs, the guides' page and the homepage's chapter on asking.

## Left out

Conversations on several computers, sharing them, folders and tags, a search through what was changed, saved requests that run by themselves.
