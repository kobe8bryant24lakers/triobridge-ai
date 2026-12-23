# Redesign a crowded slide

From the hands-on test of v0.17.4 on 2026-12-22: "After two rounds of color and layout changes through Edit Selected Slide, the user still found the dense slide unattractive", and "the selected-slide editing interface could not add cards or column charts and could only adjust existing text boxes." Offered on 2026-12-22 as "rebuild the slide with the deck layouts and put it next to the original"; the answer was "continue". Built on `docs/porcelain-guides`, in its own pull request.

## Today

- **修改选中的页** changes what is on the slide: words, fonts, colours, positions. It can't add a card, a chart or a table, so a crowded slide stays a page of text boxes, only smaller or closer together.
- **做一份 PPT** has the layouts a crowded slide needs, and native charts, but plans a whole new deck: a cover, a closing slide, at least two slides, in TrioBridge's own colours, added at the end.
- **数据图表** can take a slide's figures and puts a chart slide after it. The rest of the slide stays as crowded as it was.

## Who it is for

1. I select a crowded slide and ask for it to be done again. I get one clean slide, or two or three when it holds too much for one, right after the original, which I can compare and keep or delete.
2. My slide has key figures and a quarterly table in text boxes. I get the figures as cards and the quarters as a real chart, on one slide.
3. I say how many: "把这页拆成两页".
4. I tried changing the slide and don't like it. One click tries new layouts instead.

## Acceptance

1. **重做选中的页 / Redesign selected slides** is in the action menu, after 修改选中的页, and needs no words. Under 自动, asking for a slide to be done again, split, or made a dashboard chooses it. Asking for a new deck, a chart, or a change to a title still chooses what it does now.
2. It reads the selected slides on Send, or the ones the words name ("重做第 4 页"), up to five. The message says what was read. The model gets those slides' words with their positions, their tables, and the files and pasted text attached, and nothing else.
3. One request, then the slides, drawn as they will be: no outline to approve first, for one to three slides.
4. Every figure on the original is looked for on the new slides, on this computer. The card says that all were kept, or names the ones that moved to the notes, are missing, or are new. Pictures, charts and other objects that aren't carried over are named too.
5. The new slides look like the ones around them: the original's fonts, text and background colours, an accent from the slide or its theme, its page size. No "1 / 2" and no "Verify the content" line; a source line on the original is kept.
6. A new layout, **数据看板 / Dashboard**, puts up to four key figures, a native chart and up to three takeaways on one slide, at sizes that read from the back of a room.
7. A reply changes the result, the number of slides too ("拆成两页", "把图换成折线图").
8. The main button is 插入到第 4 页后. The original isn't changed or deleted, and the card says so.
9. A card of slide changes offers the redesign beside its quick requests, with the same words.
10. If the original has been deleted by then, nothing is written, and the card says where else it can go.
11. Both languages, both themes, 320px, keyboard and screen reader, as everywhere else.

## Approaches

- **Make the slides again with the deck's layouts, next to the original (chosen).** Everything it needs exists: the layouts, native charts, the preview, the insert after a slide. It is safe, because the original stays, and it works in every version of PowerPoint that can insert slides.
- **Add cards and charts inside the original.** Closest to what was asked for in the test, but Office.js can add shapes and not charts, the Mac and Windows windows would each need their own code, and a wrong move damages the person's slide.
- **Tidy the original's boxes on this computer.** 布局 in More tools does it already. It can't turn numbers into a chart, and the words stay too many.

## Design

### The action

- `redesign` joins `deck`, `slides` and `chart` as a card action. `CardKind` in `powerpoint/actions.ts`; the menu puts it after `slides`.
- 自动: a verb that makes a slide again with the slide as its object (重做、重新设计、重新排版、换个版式; redesign, rebuild, redo, remake), a split (拆成两页; split … into two), or a dashboard. It is tried before the deck and the chart. 重做一份 PPT stays a deck, 重做图表 a chart, 重做这页的标题 a change.
- `slideNumbers(words)`: the slides the words name. With numbers the whole deck is read and those slides are kept; without, the selected ones.
- `redesignCount(words)`: how many slides are asked for, if any.

### What is read

- The same read as 修改选中的页. For this action alone, `PresentationAccess.details` then reads what that leaves out: the cells of the slides' tables, and the theme's colours. It is optional and may fail; the redesign goes on without it, and an unread table is named as not carried over.
  - Task pane: `shape.getTable().values` (PowerPointApi 1.8) and `slide.themeColorScheme` (1.10).
  - Mac and Windows windows: one more read operation in each helper, bound to the slides just read.
- Page numbers, dates and footers are left out. A footer with words of its own, such as a source, goes on the new slides as it is.

### One request

- `src/presentation/redesign.ts` holds the prompt, the parser and the check.
- `request.slides`: for each slide its number and title, and its text boxes with position, size and font size, in reading order. A value and its label are often two boxes; the positions say which belong together.
- The deck's own writing prompt, for "1–3 slides" (three for each slide read, ten at most) or for the number asked for, then what is different here: keep every figure as written; one slide when it fits, else one point each; the title says the point; figures that compare or change over time become a chart; no cover, agenda, section or closing slide; minor wording goes to the notes.
- The reply is read as a deck, by the same parser and limits. A cover, section or closing slide becomes a statement and an agenda becomes bullets, so a slip doesn't cost another request. The original is never cited as a source.
- The words sent for decks and for slide changes don't change.

### The dashboard

- `dashboard` in `SlideLayout`: `metrics` (0–4), `chart`, `bullets` (0–3), with metrics or bullets, or both.
- Cards across the top: the figure in the accent, its label, a short detail. Under them the chart, with the takeaways beside it in a third of the width. Without cards the chart and takeaways take the height; without takeaways the chart takes the width.
- Drawn in `slide-scene.ts`, so the preview, the export and the thumbnails agree. Only a redesign is told about it.

### The look

- `slideLook(slides, base, colors)` in `src/presentation/slide-look.ts` gives a theme: the fonts and colours most of the words use, the title's own, and the background. The accent is the title's colour when it isn't grey or black, else the theme's first accent, else the colour the slide uses for emphasis, else the pane's own design. On a slide TrioBridge made, the theme is Office's default, so its own text comes first.
- 设计 on the card changes it as on a deck. 使用当前演示稿 there brings the open file's template with its logo and background; 改回原页的样式 goes back. The page size is the open presentation's, so there is nothing to choose.
- The pane's deck design isn't touched, and the next deck doesn't take this look.

### The card

- The deck card without a plan: the slide, thumbnails when there are several, 设计, 主题, 布局, 检查, the slide's own fields, and the replies.
- Under the slide: what became of the figures, and what wasn't carried over.
- The footer: 插在第 4 页之后，原页保留。 Then 插入到第 4 页后, with after the selected slide, at the end, open and download behind its arrow.

### Left out

- Pictures, charts, SmartArt and grouped objects on the original aren't read. They are named, to be copied across by hand.
- The original is never deleted or replaced.
- A whole deck in one go: more than five slides asks for fewer.
- The dashboard in a new deck's plan.
