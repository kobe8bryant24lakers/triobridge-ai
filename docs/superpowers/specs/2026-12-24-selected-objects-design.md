# Change only the selected objects

Asked on 2026-12-24, on v0.18.2: "Is it possible to select multiple objects on a PowerPoint slide and ask the AI to make changes to them?" The answer was partly. The offer to make the selection count, with fill and outline colors, was accepted with "yes".

## Today

Every connection reads which objects are selected, and the request to the model holds their IDs. Nothing says what they mean, and nothing keeps the model from changing the rest of the slide: with two of three boxes selected, a change to all three is accepted. Fill and outline can't be changed, so "make these three boxes blue" can't be done at all. On a Mac the selected objects are found by name, so two with the same name both count.

## Acceptance

1. With objects selected on a slide, **修改选中的页** changes only those. The rest of the slide goes along as context.
2. The sent message says so: 选中的 3 个对象 · 第 4 页. The card says 只改选中的 3 个对象.
3. A change the reply has for another object, for the page or for the order of slides never reaches the list. The card says how many were left out.
4. One click, 改整页, sends the same words for the whole slide.
5. The whole slide is meant, with objects selected or not, when the words say so (整页, 把这页翻译成英文, the whole slide, the slide background), and when only the cursor is in a text: that is where someone was typing, not a choice of what to change.
6. Fill and outline colors can be changed or taken away, for the selection or the whole slide: shapes, text boxes, placeholders, and the outline of lines and pictures. The list shows the color, and the before and after pictures draw it.
7. A color that can't be changed where it is, such as the fill of a table, is left out and named, and the others are made.
8. An undo in PowerPoint takes back fills and outlines like everything else.
9. The task pane, the Mac window and Windows do the same. Where one can't, it says so before anything is written.
10. The align tools, the working copy and everything that reads slides for another purpose work as before.

## Design

### What is selected

- A read says `selectedShapeIds`, as today, and `typing` when only the cursor or a piece of text is selected in one object.
  - Windows and Mac: the selection's own type.
  - Task pane: `getSelectedTextRangeOrNullObject`. Microsoft doesn't document what it answers for a selected box or a bare cursor. A report on PowerPoint for Mac 16.114 ([office-js #6839](https://github.com/OfficeDev/office-js/issues/6839)) says all of the text for a box selected by its border, and the word around the cursor otherwise. So less than all of the box's text is typing. In a box of one word a cursor counts as a selection, and 改整页 is the way out.
- On a Mac the selected objects are found by their place in the pile (`z order position`), and by name only if PowerPoint won't say. Each selected object is asked by its number: asked for all of them at once, PowerPoint 16.115 says that they don't exist. That is why the window never knew a selection before.
- On Windows and on a Mac an object inside a group counts as its group, which can be moved and sized. If the task pane names the part instead, the change is about the slide, and the message says so.

`objectsToChange(snapshot, words)` in `src/presentation/selected-objects.ts` decides: the selected objects on the slides read, or nothing when the whole slide is meant. The words are checked by `asksForWholeSlide` beside `slideScope` in `src/core/intent.ts`. 这页的三个框 and "the boxes on this slide" still mean the objects.

### The request and the reply

- `editMessages` tells the model which objects are meant and that the others are context, and to say in the summary what it left undone. Without a limit it still says what the selected IDs are, so that 这个 and "it" have a meaning.
- `readEdit(raw, snapshot, only)` drops what isn't for them before anything is checked, and counts it.
- The limit stays with the card: a reply (修改结果) keeps to it.
- With objects selected, 背景改成蓝色 is about them. The local reading of background commands, which is about pages, is skipped.

### Fill and outline

- An object has `fill` and `line`: a color, `'none'`, or null for a gradient, a picture or several colors. Neither is there when the object can't have one or PowerPoint can't say.
- A change has `fillColor` and `lineColor`: a color or `'none'`. They follow the text color in the list as 填充颜色 and 边框颜色.
- **Task pane.** `shape.fill` and `shape.lineFormat`, read in a step of their own: if PowerPoint refuses it, the slides are read without them.
- **Windows.** `Fill` and `Line` of shapes that have one of their own; never of a group, a table or a chart, whose parts have theirs.
- **Mac window.** Tried in PowerPoint 16.115 on 2026-12-24. Fills and outlines are asked object by object, because the answer for all of them at once is empty. The outline has no `visible`: one that isn't there has no style, and one with a gradient has no transparency and takes no color, so that one is left out. A weight adds an outline, and full transparency takes it away.
- What is fully transparent can't be seen, so it reads as `'none'` everywhere, and a new color makes it opaque. Half transparent stays as it is.
- **Working copy.** `spPr` first, then the placeholder's layout and master, then the shape's style. A color with modifiers reads as null.
- The slide drawings in the card draw fills, outlines and straight lines. They appear for changes of color as well as of place.
- The layout review compares a text with the box it is on, and with the page only when the box isn't filled.

### More tools

A read on 页面工具 with objects selected shows a checked box, 只改选中的 3 个对象, over the words. It rules what 生成局部修改方案 may change.

### The browser demo

Its slide used to have three objects selected at all times, for the align tools. It now has none, as after a click on a thumbnail, and the sample menu has 选中三个文本框.

## Left out

- Line width, dashes, gradients and effects.
- Deleting objects, and changing what is inside a group.
- Remembering a selection for the next request. Each one reads what is selected then.
