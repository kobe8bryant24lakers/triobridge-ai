# One chat for PowerPoint that decides by itself

Step 2 of [the assistant for the whole file](2026-12-27-whole-file-assistant-design.md). On 2026-12-27 the user wrote what it has to have:

> Required features: multi-turn dialogue; a single chat interface where the plugin and model autonomously determine the optimal approach and strategy for refining the PowerPoint presentation based on the user's requests; and an automatic editing mode that eliminates the need for manual user intervention to apply changes.

**Status: approved with the plan ("Go"), these three points first.**

## Acceptance

1. In PowerPoint there is nothing to choose before sending. The assistant sees the whole deck and what is selected, and decides: answer, change what is there, make slides again with a better layout, add, move or delete slides, or build a deck.
2. Later messages know the earlier ones and what was changed: "shorter", "the next slide too", "undo that", "why did you drop the date?".
3. **Auto-edit** applies changes without a click. It stays on once chosen, in every window. **Ask first** lists the changes with tick boxes and one **Apply**; it is what a new installation starts with.
4. A task too big for one answer goes on by itself in steps, each applied before the next, at most 12. Stop keeps what is done.
5. Every turn that changed something has **Undo**, which brings back its slides, deleted and rebuilt ones included.
6. After a change the assistant looks at the result: values PowerPoint didn't take, text that doesn't fit, objects that overlap or leave the slide, lost figures. It fixes what it can and names the rest.
7. The 13 PowerPoint requests of the comparison do what they say, or say in one sentence why they can't. They are a test in CI.
8. It works in the pane and in the separate window, on Mac and Windows, with any chat model, without tool calling.

## A turn

1. **Read.** The whole deck: for each slide its number, title, layout-relevant objects with place, size, colors and text. What is selected. Tables, when they fit. A large deck goes as a map, and the assistant asks for the slides it needs.
2. **Ask the model.** The rules, the earlier turns, the request, the deck and the attached files. The answer is JSON: `say` (what the person reads), `changes`, `read` (slide numbers to see in full), `more` (true when work is left).
3. **Check** every change here, against the slides as read and as they would be afterwards. What can't be made goes back to the model with the reason, before a person sees it.
4. **Apply**, at once or after a click. Then read the changed slides again and check them.
5. Go on while there is `more`, something to fix or something to read, up to the limits. When it stops at a limit, the answer says that not everything is done, and the next request knows what is left.

**With objects selected**, only those change. The answer has to say `beyond` when the request clearly means more, such as another slide or a new one; words that name the whole slide, the deck or a slide number say it themselves. Changes that go further without it are sent back, and left out in the end, which the person is told.

## The changes

Slides are named by number and objects by the short id in the map.

| `op` | What it does |
| --- | --- |
| `set` | One object's text, font, size, color, bold, alignment, fill, outline, place |
| `style` | The same looks for all titles or body text on some slides or all |
| `replace` | Words, everywhere they occur, keeping their formatting |
| `rebuild` | Slides made again from their content with a layout of ours, in the deck's own look, in place of the old ones. Refused where pictures, charts, media or notes would be lost |
| `add` | New slides after a number, in the deck's look |
| `delete`, `move` | Slides |
| `duplicate` | An exact copy of a slide, with its pictures, animations and notes, made before the other changes of the same answer. The model changes the copy in its next answer, when it has a number |
| `background` | Of some slides or all |
| `deck` | A whole new deck: handed to the deck builder, with its plan and design in Ask first |

New and rebuilt slides are written as in a deck today (`DeckSlide`), so charts are native and texts have limits.

## Undo

Each step notes how to go back: the old values of what was set, the new slides to remove, the exported old slides to put back, the old order. Undo runs the notes backwards. It leaves alone what the person has changed since, and says so.

## What each connection needs

| | Pane (Office.js) | Window on Windows | Window on a Mac |
| --- | --- | --- | --- |
| Delete slides | `delete`, 1.2 | `Slide.Delete` | `delete` |
| Copy a slide | `exportAsBase64` and back in, 1.8 | `Duplicate`, then `MoveTo` | copied and pasted at the end, then moved |
| Keep a copy first | `exportAsBase64`, 1.8 | `SaveCopyAs`, the whole file | the slide's package on the clipboard, which gets its old content back |
| Put them back | `insertSlidesFromBase64`, in the deck's own design | `InsertFromFile`, then its layout | pasted, then moved |
| Move | `moveTo`, 1.8 | `MoveTo` | AppleScript `move … to before …`, only upwards |
| Read a whole deck | seconds | seconds | quickly first: all texts and places at a sixtieth of a second each; fonts and colors for the selected slides and those a change is about |

Nothing is deleted without a copy at hand. Copies are kept until the window closes. A window can have several presentations open, so every step checks that the one in front is still the one that was read.

Where a connection can't do something, the rules for the model leave it out.

## The screen

- The box has "+", then **Ask first** or **Auto-edit** where the action button was, then Send. The tools for one purpose (a deck with its plan, a change of selected slides only, a redesign beside the original, a chart) are in "+". A chip says when Send goes to one of them, or to the card above, instead of the assistant.
- An answer is text, then what was done, one line a slide, with pictures of new slides; at its end **Undo** and **Show changes**. In Ask first: the list with tick boxes, **Apply 6 changes** and **Discard**.
- While it works, one line says what is happening: reading, thinking, changing slide 5, checking.
- Earlier turns stay open in the conversation.

## Where the code is

- `src/agent/deck/`: `map.ts` (the deck as the model sees it), `changes.ts` (reading and checking the model's changes), `prompt.ts`, `apply.ts` (doing and undoing), `review.ts` (looking at the result), `turn.ts` (the loop).
- `src/components/assistant/powerpoint/`: the turn's view and the mode.
- `PresentationAccess` gets `remove`, which returns the way back, and `overview` and `complete` for a deck that is slow to read.

## Left out for now

Pictures sent to the model to look at a slide, animations, pictures and icons made by a model, edits inside charts and tables, notes and comments.
