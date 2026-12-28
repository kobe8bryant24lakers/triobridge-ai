# One chat for PowerPoint that decides by itself

Step 2 of [the assistant for the whole file](2026-12-27-whole-file-assistant-design.md). On 2026-12-27 the user wrote what it has to have:

> Required features: multi-turn dialogue; a single chat interface where the plugin and model autonomously determine the optimal approach and strategy for refining the PowerPoint presentation based on the user's requests; and an automatic editing mode that eliminates the need for manual user intervention to apply changes.

The same evening they added a fourth: "Presenting the thought process".

**Status: approved with the plan ("Go"), these points first.**

## Acceptance

1. In PowerPoint there is nothing to choose before sending. The assistant sees the whole deck and what is selected, and decides: answer, change what is there, make slides again with a better layout, add, move or delete slides, or build a deck.
2. Later messages know the earlier ones and what was changed: "shorter", "the next slide too", "undo that", "why did you drop the date?".
3. **Auto-edit** applies changes without a click. It stays on once chosen, in every window. **Ask first** lists the changes with tick boxes and one **Apply**; it is what a new installation starts with.
4. A task too big for one answer goes on by itself in steps, each applied before the next, at most 12. Stop keeps what is done.
5. Every turn that changed something has **Undo**, which brings back its slides, deleted and rebuilt ones included.
6. After a change the assistant looks at the result: values PowerPoint didn't take, text that doesn't fit, objects that overlap or leave the slide, lost figures. It fixes what it can and names the rest.
7. The 13 PowerPoint requests of the comparison do what they say, or say in one sentence why they can't. They are a test in CI.
8. It works in the pane and in the separate window, on Mac and Windows, with any chat model, without tool calling.
9. The thought process shows as it goes on: what was read, how the model decided and why, what went back to it, what a look at the result found. Afterwards it is one line that opens.
10. A question changes nothing, in Auto-edit either, and neither does a request to check something. Changes that would delete slides nobody asked to delete, or leave less than half of them, wait for a click, and so do those that still miss the request after the model was told: how many slides, which ones, put together or not.
11. What waits for a click can be answered in words as well. A yes applies what is ticked, a no lets it go, and "yes, but in blue" is a new request that knows what was proposed.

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
| `arrange` | Objects below or beside each other, lined up and with equal gaps. The places are worked out here (`arrange.ts`), within the room there is |
| `text` | A new text box on some slides or all, below an object or at an edge of the slide, with `{page}` for the number of each. Its place and size are worked out here (`place.ts`). What is on most slides belongs to the deck (`repeated.ts`): when slides come, go or move here, the numbers are put right and new slides get theirs |
| `remove` | Objects off a slide. A text alone is emptied, with the box around it, which Undo fills again. With pictures, charts and tables among them the slide is copied, they are deleted on the copy, and the copy takes the slide's place: Undo brings the slide back |
| `rebuild` | Slides made again from their content with a layout of ours, in the deck's own look, in place of the old ones. Refused where pictures, charts, media or notes would be lost |
| `add` | New slides after a number, in the deck's look |
| `delete`, `move` | Slides. Two that each go after the other change places |
| `duplicate` | An exact copy of a slide, with its pictures, animations and notes, made before the other changes of the same answer. What is to be different on the copy is in its `set`, by the ids of the slide it is from |
| `background` | Of some slides or all, or none, which shows the master's again |
| `undo` | Takes back what the last request changed, or the last few, exactly as Undo does. It comes alone; the rest of the request follows with the deck as it is then |
| `deck` | A whole new deck: handed to the deck builder, with its plan and design in Ask first |

New and rebuilt slides are written as in a deck today (`DeckSlide`), so charts are native and texts have limits.

## What a small model taught

The first version was tested with scripted answers. Then conversations went through it with an open 9B model on a Mac, at first ten with 22 requests and in the end thirty-two with 115, and most of what follows came from there. A model of that size follows the rules most of the time and not always; the code has to hold where it doesn't.

- **Reading.** An answer that isn't quite JSON is read operation by operation (`answer.ts`): brackets closed twice or not at all, quotes and line breaks in a text. Slides that end up among the operations go back to the one before them; nine rebuilt slides had become one.
- **Slides as they are meant** (`settle.ts`). A dashboard without a chart becomes figures on cards, a comparison with one side a list; what is over the limit goes to the notes, and so do words under names no slide has. A chart in a column, or alone after a slide, is that slide's.
- **Sizes that fit** (`fit.ts`). "Bigger" ran out of the boxes, and the model shortened words nobody had asked about. The room below a box is used first, then the largest size that fits.
- **Nothing twice.** `more` was taken for ideas, and finished slides were made again. An answer that only goes over what this request has done ends it.
- **The best answer counts.** A correction can make things worse; then the one before it is used. It can also bring only the part that was wrong, though all is asked for: what was right before stays. Three rebuilt slides had been lost over the color of a subtitle.
- **Half done isn't done.** Asked for the whole deck in English, the model translated one title and said it was finished. What is still in the other script is given back to it as left to do.
- **Readable by itself.** `fill` was taken for the color of a text, three times in a row. A text that can't be read on its new fill turns black or white without asking.
- **Sums are done here.** Asked to line up three texts with more room between them, the model put them over each other, five times. Which objects and how is for the model to say; where each one goes is arithmetic. What was to put a slide right and makes it worse is taken back.
- **A subtitle isn't a slide.** "Delete the subtitle on slide 1" deleted slide 1, since there was nothing smaller to delete. Texts can be taken off a slide now, and a slide only goes at once when the request is for that.
- **A swap is one change.** "2 after 3" and "3 after 2", one after the other, leave everything where it was.
- **Slides are counted.** One slide of two came out as a copy beside the first, a split as a copy and a third slide, "five slides" as four, and a phone number for the last slide as a second last slide. What the request says of slides, how many and which, is held against what would come out, once.
- **A slide isn't emptied by the way.** With an op that takes texts off a slide, the model emptied slides it wanted gone, and the last one with them. All that is on a slide taken off it is the slide deleted, and that has to be asked for. Of several slides only those that are named may go.
- **Thanks ask for nothing.** To "Thanks, that is all" the model cut the deck to five slides, which had been undone before. Thanks are answered here, without a model, and so is a plain "undo that".
- **Slides have names.** "The quarterly figures as a table" made a table of the problems, two slides further on. Slides are known by their titles as well as by number, the model is told which one that is, and a change of another one waits.
- **Undo is one request back.** "Undo that" had taken back two. More only goes when the words say so. What came back is said here: the model hasn't seen it, and had counted the slides wrong.
- **Backgrounds** only change when the request is about how slides look. For "our logo in the top right corner" the model turned every slide grey, and called it a placeholder.
- **No markup on slides.** "Make the 25% stand out" put `<b><font color="#D70000">25%</font></b>` into the sentence. Markup is taken out of every text, and marks around a few words are no new text.
- **What can't be done has to be said.** Asked for page numbers, the model found no way and right-aligned every text of the deck instead. It is told what no operation does. And it kept trying to put a text box on a slide: now there is one.
- **Yes** to a proposal had gone to the model, which proposed again. It is taken for a click now.
- **Questions** are told from orders here, and their changes only proposed. "Check this deck" is one, too: it had changed a date that was right.
- **What it wasn't asked for** goes back once: slides that would be deleted, another deck instead of a better one, a change of the slide next to a copy. What would be hard to notice waits for the person, in Auto-edit too: less than half of the slides left, or a chart with figures from nowhere.
- **Copies are changed as they are made.** The model gave the copy's number before there was one, and the title went to another slide.
- **Once is enough.** Sent back to put something right, the model gave its whole answer again: "delete slide 6" took the next slide with it, and then one more, and "rebuild 5 and 6" as one took in slide 7. What was carried out is left out of later answers, the numbers in a request mean the deck as it was when it was sent, and nothing comes or goes while something is put right.
- **One thing, and the rest stays.** Asked for the page numbers to go, the model named the objects of six slides in one list, and the texts of five of them were emptied; asked for one more slide, it rearranged the ones around it. Requests that are only about page numbers, about new slides or about slides to delete change nothing else.
- **Page numbers are one thing.** They are listed as such and changed by name, on all slides at once. The model had written "2 of 10" for every 2 it found, and "15 million" became "1 of 105 million". Figures are replaced whole, and a text whose own figures would turn into others waits for the person.
- **Where a slide goes.** "Move the risks slide before the stores" came as "slide 6 after 5", which is where it was, three times in a row. Where a request names a slide and the one it is to go beside, the order is worked out here.
- **Nobody's words are made up.** Asked for a quote from the CEO, the model wrote one, and when that came back, wrote it without quotation marks or on a slide of its own. New words for a quote that nobody gave go back once and then wait for the person.
- **Undo in words** needs an operation of its own. Asked to put two merged slides apart again, the model tried to write them from memory.
- **Figures from nowhere.** New figures are looked up in the slides, the files and the conversation, or worked out from two of one slide; a chart's have to be there as they are. The others go back once and are then named to the person. Statements that are new altogether are named as well: "below the industry average" was on a slide that had never said so.
- **The truth.** When nothing was changed, the answer says so, whatever the model says, and the next request knows it. "Delete the slide you just added" took one of the person's own before.
- **A deck of its own** gets the open one as a source. With only a brief, its figures were made up.
- **A slide made again keeps its words**: those the new one leaves out are in its notes, which the model sees from then on. The speaker notes of the old slide go on with the new one, on this computer only.
- **An example is not a source.** The two years in the example of a chart turned up in answers about decks that had none. It now says last year and this year.

## Undo

Each step notes how to go back: the old values of what was set, the new slides to remove, the exported old slides to put back, the old order. Undo runs the notes backwards. It leaves alone what the person has changed since, and says so.

## What each connection needs

| | Pane (Office.js) | Window on Windows | Window on a Mac |
| --- | --- | --- | --- |
| Delete slides | `delete`, 1.2 | `Slide.Delete` | `delete` |
| Copy a slide | `exportAsBase64` and back in, 1.8 | `Duplicate`, then `MoveTo` | copied and pasted at the end, given its looks again, then moved |
| Keep a copy first | `exportAsBase64`, 1.8 | `SaveCopyAs`, the whole file | the slide's package from the clipboard, which gets its old content back |
| Add a text box | `addTextBox`, 1.4 | `AddTextbox` | a new `text box` |
| Delete objects | `shape.delete`, 1.4 | `Shape.Delete` | `delete`, the highest number first |
| Put them back | `insertSlidesFromBase64`, in the deck's own design, then its looks | `InsertFromFile`, then its layout and looks | the package opened as a presentation, its slide copied from there and pasted, given its looks again, then moved |
| Speaker notes, for a slide made again | in the file from `exportAsBase64`, 1.8 | `NotesPage` | the notes page's text box |
| Move | `moveTo`, 1.8 | `MoveTo` | AppleScript `move … to before …`, only upwards |
| Read a whole deck | seconds | seconds | quickly first: all texts and places at a sixtieth of a second each; fonts and colors for the selected slides and those a change is about |

Nothing of the person's is deleted without a copy at hand; new slides that Undo takes out again need none. Copies are kept until the window closes. A window can have several presentations open, so every step checks that the one in front is still the one that was read.

### What real PowerPoint does

Measured in PowerPoint 16.115 for Mac on 2026-12-28, through the separate window's own path:

- **It takes no slide from anyone else's clipboard.** Undo put the kept package there, and PowerPoint answered "Parameter error". The package is a presentation that says it may hold macros: opened as `.pptm`, its slide can be copied from there.
- **A pasted slide loses its looks**, even within one presentation: its own background, whether it hides the drawings of its master, and any design but the first. It keeps its objects, notes, animations, transition and timing. So what can be set again is: backgrounds of one or two colors, the drawings, and the layout of a slide that has the same one. New slides had lost the color of their pages this way since the window could insert them; a picture behind a new slide becomes an object at its back.
- **What can't be set again stays.** That is a slide with a picture, a pattern or more colors behind it, and on a Mac the last slide of a design, which goes with it. The window doesn't delete, copy or replace such a slide: a new one comes beside it, the rest of the request goes on, and the answer says which slide it is and what to do. The pane on a Mac brings the design along instead.
- **On Windows**, which hasn't been measured, the connector finds out by itself: it tries whether PowerPoint brings such a background along before it deletes anything, and tells a design that would go to stay until the slide is back.
- **A slide that comes back has the ID it had before**, so names for it may not lead in circles.
- **Line feeds within a text of speaker notes are dropped.** Each line is a paragraph now.
- Undo goes on when the person has deleted a new slide already.

Where a connection can't do something, the rules for the model leave it out.

## The screen

- The box has "+", then **Ask first** or **Auto-edit** where the action button was, then Send. The tools for one purpose (a deck with its plan, a change of selected slides only, a redesign beside the original, a chart) are in "+". A chip says when Send goes to one of them, or to the card above, instead of the assistant.
- **Thought process** first, open while it works and folded afterwards. The model writes its part in a field of its own, `think`, before anything else, in the language of the request; no reasoning model is needed for it.
- An answer is text, then what was done, one line a slide, with pictures of new slides; at its end **Undo** and **Show changes**. In Ask first: the list with tick boxes, **Apply 6 changes** and **Discard**.
- While it works, one line says what is happening: reading, thinking, changing slide 5, checking.
- Earlier turns stay open in the conversation.

## Where the code is

- `src/agent/deck/`: `map.ts` (the deck as the model sees it), `answer.ts` (reading what the model answers), `changes.ts` with `settle.ts` and `fit.ts` (checking its changes and making them fit), `prompt.ts`, `apply.ts` (doing and undoing), `review.ts` (looking at the result), `turn.ts` (the loop).
- `src/components/assistant/powerpoint/`: the turn's view and the mode.
- `PresentationAccess` gets `remove`, which returns the way back, `discard` for slides made here, `copy`, `notes`, and `overview` and `complete` for a deck that is slow to read.

## Left out for now

The thinking word by word while the model writes it, which needs streaming in the four places that talk to a model. Adding pictures and shapes, and looks for a few words of a text. Pictures sent to the model to look at a slide, animations, pictures and icons made by a model, edits inside charts and tables, notes and comments.
