# Apply the changes that can be applied, and name the rest

Reported on 2026-12-23, on v0.17.4: "It got failed to apply about 30 changes for selected ppt page. Return ppt page got changed." On its own branch, on top of `feat/redesign-slides`.

## Why it fails

**修改选中的页** is all or nothing, twice.

- **Before writing,** the slides are read again and must match what was read on Send in every value: text, font, size and place of every object, and the order of every slide in the deck. One box nudged by a point, a slide added elsewhere, or a size PowerPoint fitted by itself, and all thirty changes are refused with 页面或内容已变化，尚未应用改动。
- **After writing,** the task pane reads every value back and must find what was asked for. PowerPoint has its own say in some: text shrinks to fit its box (every box TrioBridge makes is set to), a box grows with its text, a picture keeps its proportions, a line break is `\r`. One such value, and the card says Office 可能已应用部分改动，尚未确认全部成功, although PowerPoint made all thirty. The page did change, and the card treats it as a failure and drops the proposal.
- **If PowerPoint refuses one change,** the task pane stops halfway, and the Mac and Windows windows take back everything.

With one change none of this is likely. With thirty on a crowded slide it is close to certain. Both messages are reproduced by `tests/presentation-apply.test.ts` with a stand-in that fits text to its box. The desktop window has no check after writing, and made five such changes to the same deck.

### What real PowerPoint showed

Tried the same day in PowerPoint 16.115.3 for Mac, through the desktop window's own code, on a scratch slide of thirty boxes.

- The refusal before writing is what happens. With one box moved by a point after Send, v0.17.4 refused all thirty changes with the reported message.
- It takes even less than that. Moving one box made PowerPoint fit two other, untouched texts to their boxes, from 14 pt to 12 and to 8. So any edit on a crowded slide changes values elsewhere on it.
- Setting a text's size turns its fitting off, so a size that is asked for comes back as asked. Whether the task pane sees fitted sizes for changes it made isn't known; it couldn't be tried.
- A line feed written from outside is dropped, and two paragraphs become one line. Paragraphs need `\r`.

## Acceptance

1. Thirty changes are made although PowerPoint fits some values itself. The card says 已应用 30 项改动, and quietly lists the values that came out differently, with what was asked for.
2. Work done on the slides while the model was thinking doesn't stop the changes: another object moved, a slide added, words edited in a box the proposal only restyles.
3. Words edited since Send are never overwritten. That change is left out, and named with why. The others are made.
4. A change PowerPoint refuses is left out and named. The others are made, in all three hosts.
5. If nothing could be made, nothing is written. The card says so, and when it was PowerPoint that refused, the proposal stays usable.
6. 可能已应用部分改动 is said only when the slides can't be read back after a write.
7. Another presentation in front, a deleted slide, a different page size, and a new order for slides that have moved are still refused.

## Design

- `src/presentation/apply-check.ts` holds both checks as pure functions. `stillApplies(reviewed, now, proposal)` gives the changes that can be written and the ones left out. `outcome(written, before, after)` compares what was asked for with what is there: a change of which nothing took is left out too, and any other value that differs is listed.
- `PresentationAccess.apply` returns `AppliedEdit`: `snapshot` as before, `left` (`changed`, `deleted` or `refused`) and `differs` (which value, and what it is now).
- **Task pane.** One batch as today, so one step to undo. If PowerPoint refuses it, the slides are read again and each remaining change goes on its own. Text is always written against what is there, so nothing is written twice.
- **Mac and Windows windows.** The helper makes each change on its own and puts one object back if it is refused. It returns what it left out; the read that already follows gives `outcome` the rest. On the Mac an object is known by its position, so it also has to have the same name and kind, and the same words or place, as before.
- **Line breaks.** Text is written with the breaks the box already uses, and `\r` in the desktop windows, so paragraphs stay paragraphs and only what changed is rewritten.
- **The card.** Under the summary: 没有应用 2 项 with each object and why, as something to look at. Then PowerPoint 调整了 3 处, closed, with each value and what was asked for. The footer counts what was made. More tools and applying a theme say the same.

## Left out

- Taking back what was made when something else was refused. Undo in PowerPoint does that.
- Asking before leaving a change out. The card names it, and a reply or a new request can do it again.
