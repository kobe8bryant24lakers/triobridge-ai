# One chat for Word that works on the whole document

Step 4 of [the assistant for the whole file](2026-12-27-whole-file-assistant-design.md), after [PowerPoint](2026-12-27-powerpoint-chat-design.md) and [Excel](2026-12-28-excel-chat-design.md). Started on 2026-12-30 ("do other tasks").

**Status: approved with the plan.** Merging and releasing wait for a word.

## Acceptance

1. In Word there is nothing to choose before sending. The assistant sees the whole document and what is selected, and decides: answer, correct words, rewrite, add or take out paragraphs, move sections, set headings, lists and looks, fill tables, write comments.
2. The eight Word requests of the comparison do what they say. They are a test in CI:
   - Proofread this document for unclear language and inconsistent terminology.
   - Write an executive summary at the top.
   - Adjust the headings, numbering and formatting.
   - Compare the renewal and termination clauses and list questions for legal.
   - Organize this operating plan into goals, owners and milestones.
   - 检查全文的错别字和前后不一致的术语
   - 把所有“客户”改成“用户”，并统一标题格式
   - 在开头加一段摘要
3. **Changes are tracked changes**, word by word: correcting one word marks one word, and what stays keeps its formatting, links and footnotes. This can be turned off.
4. Later messages know the earlier ones and what was changed: "shorter", "also in the appendix", "undo that".
5. **Ask first** and **Auto-edit** work as in the other two, with the same switch and the same stored choice.
6. The thought process shows as it goes on.
7. **Undo** takes back a whole request, and leaves alone what the person has changed since. **Accept** takes over the tracked changes of a request with one click.
8. After a change it looks at the result: figures that got lost, words that repeat, a term that is still there in its old form, heading numbers out of order. It puts right what it can and names the rest.
9. Paragraphs that an answer names can be clicked.
10. Long documents are worked through in parts, without being asked again.
11. It works in the pane and in the separate window, on Mac and Windows, with any chat model, without tool calling.
12. It has run in real Word for Mac before it is released.

## Approaches

- **A. Words within paragraphs (chosen).** The model names paragraphs and gives new words. What differs is worked out here and put in word by word, with Word's own Track Changes on. What isn't touched can't be damaged.
- **B. Whole paragraphs as Office XML.** One call for text and markup, and any author's name on the changes. It brings styles, numbering and an empty paragraph along, and Word for Mac's scripting has no such call.
- **C. Text only, as today.** Replacing the selection loses its bold words, links and footnotes, and nothing outside the selection can be reached.

## A turn

As in Excel: read, ask the model, check its changes here, apply them at once or after a click, look at the result, and go on while there is something left, at most twelve times.

### What is read

The main text, paragraph by paragraph: words as they read now (without what a tracked change takes out), style and what it means whatever Word's language is, list signs, table cells, fonts and spacing where a paragraph has one of each. Comments with the words they are on. The selection. Whether changes are tracked, and whether the document can be edited.

Headers, footers, footnotes, text boxes and pictures aren't read. The model is told what there is of them.

### What the model sees

Up to 60,000 characters. Every paragraph has a number, `¶12`, which is also how answers name it:

```
¶1 (Title) Operating plan 2027
¶2 # Goals
¶3 We want to open two shops.
¶4 • North by May
TABLE 1, ¶5–¶10, 2 rows × 3 columns
  row 1 (¶5–¶7): Milestone | Owner | Due
  row 2 (¶8–¶10): Lease signed | Ann | 1 March
¶11 The budget is in the appendix. [comment c1 by Ben on “appendix”: Which one?]
```

- **NOTICED**, found here in all paragraphs: words that come twice, stray spaces, half-width punctuation in Chinese text, a term in several spellings, headings that are only bold text, levels that are skipped, typed numbers out of order, lists typed with a dash, looks that differ from most others, empty paragraphs, places still to be filled in. So "proofread" and "adjust the headings" don't depend on what a model overlooks, and small models see what there is to do.
- **LAST CHANGED**, what is selected, attached files and the conversation, as in Excel.
- **A document that doesn't fit** is shown as an outline, with the paragraphs that the request names, those around the selection and one part in full. The model can ask for others (`"read":["¶120-¶160", {"find":"termination"}]`), or say `"next":true`: then the next part follows by itself, with what it noted of the parts before. In Ask first the changes of all parts come as one list.

## The changes

| `op` | What it does |
| --- | --- |
| `edit` | Other words for some words of a paragraph |
| `rewrite` | A new text for a paragraph. Only what differs changes |
| `replace` | A word or term everywhere, or in some paragraphs: whole words, with the capitals of what was there, and with exceptions, such as 客户端 where 客户 becomes 用户 |
| `insert` | New paragraphs, headings, lists and tables, written in Markdown, before or after a paragraph. They look like their neighbors of the same kind |
| `delete`, `move` | Paragraphs, or a section by its heading |
| `style`, `list` | Heading levels, title, quote, body and the document's own styles; bullets, numbers or none |
| `format` | Bold, italic, underline, color, highlight, size, font, alignment and spacing, of paragraphs or of some words; the looks of another paragraph; nothing of its own |
| `tidy` | Spaces, repeated words, punctuation, quotes and empty paragraphs. The model says what, every paragraph is done here |
| `renumber` | Typed heading numbers in order |
| `cells`, `rows`, `columns` | Of a table: other words in cells, new rows and columns, or fewer |
| `comment`, `reply`, `resolve` | Comments |
| `settle` | Accepts or rejects tracked changes that are there |
| `undo` | What the last requests changed, exactly as Undo does |

They are worked out one after the other on a draft, by the paragraph numbers the model was shown.

**Checked before anything is written:** the paragraphs are there and hold the words; nothing outside the selection changes; no figure, name or link gets lost in a rewrite; new figures come from the document, the files or the conversation; the text keeps its language unless it is to be translated; proofreading corrects and doesn't rewrite; a term that was to go is gone everywhere.

**What waits for a click, in Auto-edit too:** deleting what nobody asked to delete, a rewrite that leaves less than half of a text that wasn't to be shortened, figures from nowhere, changes to a question, accepting or rejecting somebody else's tracked changes unasked.

## Doing and undoing

A connection to Word carries out a list of small steps in one go (`DocumentAccess.run`): change words, add, remove, move, dress, tables, comments, tracked changes. Each names a paragraph by its number and by its words, and is refused when they aren't there any more. What to do, and how to take it back, is worked out in one place for all of them (`apply.ts`).

- **Tracked:** Track Changes is turned on for the steps and put back as it was. Afterwards the tracked changes that weren't there before are noted. Undo rejects those, and Accept accepts them.
- **Not tracked, or accepted since:** Undo writes the old words where the new ones still are, and gives back the old style and look.
- **Changed since:** a paragraph that doesn't read as it was left stays, and the answer says so.
- Before anything is written the document is read again. Paragraphs are found by their words, so what the person typed above in the meantime does no harm.
- Words with a footnote, a picture or a field between them aren't replaced as a whole.

| | Pane (Office.js) | Window on a Mac | Window on Windows |
| --- | --- | --- | --- |
| Needs | WordApi 1.6: Microsoft 365, Office 2024, Word for Mac 16.76. Older ones keep today's actions | Word's scripting | Word's object model |
| Words | found by searching the paragraph | by their place, checked against what is there | the same |
| Tracked changes | `TrackedChange` | `revision` | `Revisions` |

## The screen

- The box, the switch, the answers with their changes, **Undo**, **Show changes** and the thought process are those of the other two.
- A change shows where it is, by the heading above and the first words, and the old and new words as they will be marked. New paragraphs show as they will look. **Show in Word** selects the place.
- "+" has **Reference files…**, **Paste text**, **Selected text only**, which sends nothing else, **Track changes**, and **Report…** with its outline and sources. Rewriting, translating, summarizing and drafting are asked for in words.

**What is sent:** each request sends the text of the document and its comments to the person's model, as far as they fit. Pictures, headers, footers and footnotes aren't sent. The guides and the homepage say so. **Selected text only** sends just that.

## Where the code is

- `src/document/`: what a document is (`types.ts`), which words differ (`edits.ts`), new text from Markdown (`blocks.ts`), what looks wrong (`noticed.ts`), and a document in memory for the browser demo and the tests (`memory.ts`).
- `src/agent/doc/`: the map, the rules, the changes, doing and undoing, the look at the result, and the turn. What it shares with the others is in `src/agent/shared/`.
- `src/office/document.ts`, `offline/mac/document-mac.js` and `offline/windows/Document.cs`: the connections.

## Left out for now

Headers, footers, page numbers, tables of contents, footnotes, pictures, sections, margins, columns, equations, automatic numbering over several levels, mail merge, text boxes. The model says so, and where Word has it.

## Changes during implementation

Three runs of 22 conversations with a small open model, and random documents with random requests, brought these to light.

- **Slips are only shown where the request is about them,** and only the kinds it is about. A model that sees them corrects them, whatever it is asked for. Where a text is proofread, plain ones that the model overlooks are put right here.
- **What goes back to the model once,** besides what is listed above: changes to paragraphs that the request isn't about, texts that are for other paragraphs than those they would take the place of, a section that is still not where it was to be moved, several remarks in one comment, comments that were dealt with and have no answer, paragraphs that a translation left out, longer words that a term is a part of.
- **"Shorter", "as a list"** go on with what was changed last, where that is one place. The model is told so beside the request.
- **Operations are taken as they are meant.** Places, rows and sections go by their words as well as by their numbers. A table that is written anew takes a line for each row. Text that is written anew in one place and deleted in another moves. Structured text takes the place of the paragraphs it was made of. A short line above new text becomes its heading.
- **Undo is only offered to the model when the request can mean it,** and never reaches over a proposal that wasn't applied.
- **Two tables never touch.** Word would make one of them, so an empty paragraph stays or is put between them, also while Undo brings them back.
- **Comments on a Mac:** Word's scripting can write them and take them out, and neither answer nor close them. In the separate window on a Mac the model is told so, and comments that are dealt with are taken out.
- **On Windows** the pane works through Word's objects as well, like the window. A request is one entry in Word's own Undo there.
- **Reading is quick where it can be:** on Windows the whole text comes with one question wherever every sign has a place of its own.

## How it is tested

- What is asked, checked and written, on a document in memory: `tests/agent-doc-*.test.ts`, `tests/document-*.test.ts`.
- 250 random documents with two random requests each, tracked and not: Undo gives back what was there, and never touches what the person wrote.
- The pane against a stand-in for Office.js that keeps text in runs, both helpers of the window against one that keeps it as characters. What isn't documented about the real Word is tried both ways. The connector for Windows runs as a program there, in CI on Windows.
- **Accepting as well as undoing:** what a document becomes when its tracked changes are accepted is what was shown before, and rejecting them gives back what was there. This is a test of its own, also with requests by chance.
- In real Word for Mac, see below.

## What real Word does otherwise

On 2026-12-30 and 31 the separate window was tried with Word 16.115.3 for Mac, on new, unsaved documents and with answers written beforehand: every step held against the document in memory, tracked and not, a conversation of twelve requests both ways, 88 random documents with a random request each, fifteen cases about deleted text at the end of a document, and a report of 109 paragraphs. What was undone read and looked as before, except for what the last point names, and what was accepted as it had been shown. One difference was left alone: when all of a document is deleted, the empty paragraph that stays has the style of the title that stood there. What had to change, in both separate windows:

- **A question takes a sixtieth of a second, whatever its size, and eight askers at once are answered as quickly as one.** What has to be asked paragraph by paragraph is shared among eight helpers. A few questions about all paragraphs together take longer with every paragraph, up to 16 seconds for 1,000, and aren't asked. The report is read in 3.5 seconds, and all of 48 corrections are taken back in one.
- **A paragraph whose end is deleted is a part of the next one,** for lists, styles and counting. What stands there on the screen as a paragraph ends with a mark further down, and that mark says how it looks. A title above a deleted section kept its look only until the deletion was accepted. How words stand is read from the mark that ends them now, and written to it.
- **Some marks don't go:** the last one of the document, and the one before a table. The end of the paragraph above goes instead.
- **A range that is exactly a table only loses its words.** The table itself has to be deleted, and is told twice in the list of changes.
- **Rejecting everything at once leaves a change at the very last mark.** It is rejected on its own.
- **Lists have levels only when they are made as the buttons make them,** one level at a time. In the style List Paragraph the button starts one level further down. Right below a list it goes on with that one, and sometimes with one further up, unless it is told to begin anew.
- **A style takes away a list that was made by hand,** so styles come first and lists after them.
- **New rows look like the row beside them,** with the bold words of the heading, and a new table takes over the looks of the paragraph it is put into. Both are set back.
- **The colors of a theme are told by their names,** with a shade. Dark blue headings had been read as yellow.
- **Word says that a range has no fields and no tracked changes,** however many there are. They are counted by asking for one after the other.
- **The style of words in a table** is told as that of the table, and links are made in the document, not in a range.
- **Without tracked changes, Undo puts a deleted paragraph back with one look for all of its words.** Single words that were bold or colored in it aren't. With tracked changes, which are on unless they are turned off, nothing gets lost.

Untried: the pane inside Word, Windows, and a large model.
