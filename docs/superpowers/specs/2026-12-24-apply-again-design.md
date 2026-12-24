# Apply as often as you like, and as much as there is

Reported on 2026-12-24, on v0.19.0: "Another issue that don't limit the changes to apply for one time." It can be read in two ways. Both are true of **修改选中的页** today, so both are fixed.

- **Only once.** After 应用, the card drops its list. Changes that were left unticked are gone, and after an undo in PowerPoint the same changes can't be applied again. Either way the person has to ask the model again.
- **Only so many at a time.** Each of these stops a request, and only the first names a number the person can do something about:

| Where | Cap |
| --- | --- |
| A request to the model, slides and files together | 60,000 characters, about 15 to 20 ordinary slides |
| A proposal, in the page, the desktop windows and the prompt | 600 changes |
| A read on Mac and Windows | 350 objects, 60 slides |
| A read in the task pane | 1,500 objects, 60 slides, 150,000 characters |
| A reply | As much as the model writes at once. On services that stop at 4,096 tokens that is roughly 30 to 40 changes, and a reply cut there was thrown away |

A third thing has the same effect: one change in the reply that can't be made, such as a box moved off the slide, refuses all the others before anyone sees them.

## Acceptance

1. After 应用, the card still has its changes, folded under one line. The applied ones say so. Any of them can be ticked and applied, as often as wanted: those left out the first time, and after an undo the same ones again.
2. The footer says what the last 应用 did. As soon as something is ticked again, it has the button back.
3. Words edited in PowerPoint in the meantime are still never overwritten.
4. A change the reply asks for that can't be made is left out and named with why. The others are shown. Only a reply with nothing usable is an error, as before.
5. There is no cap on the number of changes or objects. A deck of up to 500 slides can be read, changed and applied in the task pane and on Mac and Windows.
6. Slides that don't fit in one request go to the model in parts. The wait says which slides it is at, 停止 stops it, and 重试 goes on from the part that failed.
7. What fits in one request works exactly as today: one read, one request, one 应用.
8. A reply that the model's length limit cuts short is gone on with: the changes it had finished are kept, the rest is asked for, and it is one list. The wait counts the changes so far. If the model gets no further, the card shows what came and says that some is missing.

## Design

### The card keeps its changes

- The card keeps the proposal and the slides as they were read on Send. `Apply` already reads the slides again by ID and compares each object with them, so the same proposal can be applied again: an object is as it was read, or as it was asked for, or someone edited it and its words are left alone.
- After 应用 nothing is ticked. The list is behind one closed line: 还有 5 项没有应用 or 再次应用…. Applied changes carry 已应用.
- A reply (修改结果) still needs a proposal of which nothing has been applied. After that the next request is a new one and reads the slides again, as today.
- The desktop windows' token for the slides stays good after an edit. It was used up by it, from the time when any change on the slides refused the next one. The helper still checks the presentation every time.
- The Mac helper knows an object by its place in the pile, its name and kind, and its words or place. Words and place may now also be the ones the change asks for.
- **More tools** goes on from the slides as they are after 应用, as today. The changes left unticked stay in the preview.

### One impossible change

`readEdit(raw, snapshot)` reads a model's reply change by change with the same rules as `validateEdit`. What fails is listed with its reason; two entries for one object become one. `validateEdit` stays strict for everything else, and still checks what goes to PowerPoint.

### A whole deck, in parts

- `editParts(context, snapshot, brief)` returns the slides as they are when they fit in one request. Otherwise it cuts them, in order, into parts of at most 24,000 characters and 90 objects, so that the reply fits a model's output too.
- The parts go one after the other, not at once. Each is told which slides it has, and gets the first part's summary and a dozen of its changes, so that sizes, colors, terms and wording stay the same through the deck. Consistency is worth the wait: a part takes about as long as a request does today.
- The parts' changes are one proposal in one list, with one 应用. The order of slides can only be changed when all of them fit in one request; the reply says so otherwise.
- A reply to a deck in parts goes through the parts again, each with its own changes.
- 重试 keeps the parts that are done.

### A reply that is cut short

- `askAboutSlides` in `src/presentation/edit-asking.ts` asks about the parts and puts the answer together. The answer so far belongs to the caller, so that 重试 goes on from there, also in the middle of a part.
- The error for a reply cut at the length limit now carries what was written. Everything up to the last complete change is kept and closed as valid JSON. It goes back as the model's own turn, with a request for only the part not written yet (`buildContinuation`), within the shared service's 16 messages and 150,000 characters: the oldest turns make room.
- It goes on as long as each reply changes an object that none before it did. A model that repeats itself, goes on in the middle of its JSON or refuses the longer question ends it, and what came is shown with a note. A lost connection or a rate limit is an error with 重试, as always.
- Nothing finished at all is the same error as before.
- Other work still refuses a cut reply: half a document or half a plan can't be used.

### Reading and writing in groups

- **Mac and Windows.** A helper process has 95 seconds. When a read is too large for one, it answers with how many objects each slide has, and the session reads the slides in groups of about 150 objects. An edit goes the same way, and only over the slides it changes. If a later group fails, the changes it had are named as not applied, and what the slides are like by then is read as always.
- **Task pane.** Slides are loaded 25 at a time. A write stays one batch, so one step to undo.
- The caps on changes, objects and characters go. 500 slides stays: it is the cap on opening a deck at all.

## Left out

- Asking for the parts at the same time. It would be faster, but each part would choose its own sizes and terms, and services limit how many requests run at once.
- Changing the order of slides in a deck too large for one request.
- A cap or a question before many requests. The wait shows how far it is, and 停止 is there.
