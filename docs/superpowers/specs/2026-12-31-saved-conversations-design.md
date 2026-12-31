# Conversations that are kept, and requests that can be saved

Step 5, the last one, of [the assistant for the whole file](2026-12-27-whole-file-assistant-design.md), after [PowerPoint](2026-12-27-powerpoint-chat-design.md), [Excel](2026-12-28-excel-chat-design.md) and [Word](2026-12-30-word-chat-design.md).

**Status: a proposal. Nothing is built before it is approved.**

## Why

A conversation is gone when the pane is closed, when Office quits, and when the app updates itself, which it says today. The next day nobody knows any more what "the second version" was, and the assistant asks again. Requests that come every week, such as the monthly report's cleanup, are typed anew each time.

## Acceptance

1. A file that is opened again shows its last conversation, and the assistant knows it: "shorter" works a day later. An update of the app keeps it too.
2. **Earlier conversations** lists them, those of this file first, each with its first words, the file, the day and the number of requests. One can be opened, read and searched. It can be gone on with when its file is open.
3. **New conversation** begins another one. The old one stays in the list.
4. One conversation, or all of them, can be deleted, and keeping can be turned off. Then nothing new is written, and what is there goes on request.
5. **Nothing leaves the computer.** What is kept is sent to nobody. As now, a request takes along the latest turns of its own conversation, and says so.
6. A request can be saved with a star, gets a name, and is offered above the box and in "+". It can be changed and deleted. A saved request may have a blank to fill in: "Sum up … by department".
7. The separate window and the pane show the same conversations and saved requests.
8. The demo on the website keeps nothing.

## Approaches

- **A. On this computer, in the folder of the models (chosen).** Readable for this account only, the same for window and pane, and gone with one click. It doesn't go along to another computer.
- **B. In the document.** It would go along with the file, also to everybody who gets it by mail. Requests and answers say more than most people want to pass on.
- **C. In the storage of the browser.** Quick to build, but the window and the pane each have their own, it is small, and the system may clear it.

## What is kept

One file for each conversation, `conversations/<id>.json` beside the models:

- the app, the name and the place of the file, when it began and when it was last used
- for each request: the words, the answer, the thought process, the changes with their old and new words as the answer lists them, whether they were applied, accepted or taken back, and the names of attached files

Not kept: the text of the document beyond what is quoted there, attached files, pictures, keys.

The newest 200 conversations are kept, for 90 days since they were last used. What is older goes by itself. The first time something is kept, one line above the box says so, with a way to the setting.

**Which file it is** is told by its place. A document that was never saved keeps its conversation under its name until it is closed, and takes it along when it is saved. After a file is moved or renamed its conversations are still in the list, and going on with one from there ties it to the open file.

## What comes back, and what doesn't

- The model gets the earlier turns as it does now: the latest ten within 16,000 characters.
- **Changes from before can't be taken back with Undo after a restart.** What they changed is known by numbers that Office gives anew each time. The answer says so. In Word tracked changes can still be rejected one by one, and Office's own history is not touched.
- Proposed changes that weren't applied are shown, but have to be asked for again: the document may have changed since. "Yes" does that.

## Where the code goes

- `scripts/conversation-store.mjs`: reads, writes, lists and deletes, with the rules of the models' store: private files, written beside the old one and then put in its place, damaged ones left aside instead of deleted. Used by the pane's service and by the window's worker, under the same guard as updates (`/local-app/`).
- `src/core/kept.ts`: what a kept conversation is, and how the page asks for it.
- A turn of each app can be written down (`kept()`), and read back as one that is over: it shows, it is known to the ones after it, and it can't change anything.
- `src/components/assistant/History.tsx` and `SavedRequests.tsx`, and a switch with **Delete all** in **Model settings → About**.

## Order

One pull request: the store with its tests, turns written down and read back in all three apps, the list, saved requests, then the guides' page and the homepage's chapter on asking.

## Left out

Conversations on several computers, sharing them, folders and tags, a search through what was changed, saved requests that run by themselves.
