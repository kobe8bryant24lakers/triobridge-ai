# One chat for Excel that works on the whole workbook

Step 3 of [the assistant for the whole file](2026-12-27-whole-file-assistant-design.md), after [PowerPoint](2026-12-27-powerpoint-chat-design.md). Chosen as the next step on 2026-12-28 ("Go").

**Status: approved with the plan.** Merging and releasing wait for a word.

## Acceptance

1. In Excel there is nothing to choose before sending. The assistant sees every sheet and what is selected, and decides: answer, change cells, add columns, clean up, sort, summarize, format, make charts, tables and new sheets.
2. The nine Excel requests of the comparison do what they say, or say in one sentence why they can't. They are a test in CI:
   - Why am I getting an error in cell B145?
   - Clean up this sheet: fix labels, remove duplicates and standardize the formatting.
   - Compare trends across the three tabs.
   - Build a formatted monthly budget with categories, totals, and charts.
   - Update the table for a 5% price increase.
   - 把这张表的日期格式统一，删除重复行
   - 加一列毛利率，并画一张柱形图
   - 把负数标成红色
   - 按部门汇总，放到新工作表
3. Later messages know the earlier ones and what was changed: "as a line chart", "only for 2026", "undo that".
4. **Ask first** and **Auto-edit** work as in PowerPoint, with the same switch and the same stored choice.
5. The thought process shows as it goes on.
6. **Undo** takes back a whole request: values, formulas, looks, inserted and deleted rows and columns, a sort, tables, charts, rules and new sheets. Cells the person has changed since stay, and the answer says how many. What can't be brought back, such as a deleted sheet, waits for a click in Auto-edit too.
7. After a change it looks at the result: new formula errors, references to nothing, texts where numbers should be. It puts right what it can and names the rest.
8. **Figures in answers are worked out here, from all rows.** A model that adds up a hundred numbers in its head gets them wrong.
9. Cells that an answer names can be clicked.
10. Files can be attached in Excel too.
11. It works in the pane and in the separate window, on Mac and Windows, with any chat model, without tool calling.
12. It has run in real Excel for Mac before it is released.

## A turn

As in PowerPoint: read, ask the model, check its changes here, apply them at once or after a click, look at the result, and go on while there is something left, at most twelve times.

### What is read

- **Overview:** the sheets with their used ranges, tables, charts, frozen rows and filters, which ones are hidden or protected, the active sheet and the selection.
- **Cells:** values, formulas and number formats of all sheets, up to 200,000 cells a request: first the active sheet and those the request names. Of a sheet that is too large the first 5,000 rows are read, and every row of a column that a change or a sum is about.

### What the model sees

Up to 60,000 characters:

- Each sheet is cut into the blocks that stand on it, with the title, header, body and total rows told apart (`profile.ts`).
- A block that is small enough is shown whole, with row numbers. Of a larger one: the header, the first and last rows, and for each column what all rows say of it: kind, range, sum, how many different values and the most common ones, the formula it is filled with.
- **What looks wrong**, found here in all rows: errors with the cells they refer to, numbers and dates that are texts, labels that differ only in case, spaces or full-width forms, duplicate rows, empty rows, a number among formulas, several formats in one column. So "clean up this sheet" needs no reading of a thousand rows, and small models see what there is to do.
- The cells that the request names, with the cells their formulas refer to.

It can ask for more in `read`: ranges, or a calculation (`{"from":"Sales!A1:F900","by":["Region"],"show":["sum Revenue"],"where":…}`), which is worked out here (`query.ts`).

## The changes

Cells are named as in Excel: `Sales!B2:B40`.

| `op` | What it does |
| --- | --- |
| `set` | Values, or one formula that is filled over the range as Excel fills it |
| `column` | A new column in a block: name, formula or values, format. It gets the looks of its neighbor; the total row stays as it is |
| `clean` | Texts, numbers and dates in place: spaces, case, "1,200" to 1200, "2026/3/5" to a date, one label for several spellings, empty cells filled with a value or with what stands above. The model says what, every row is done here |
| `replace` | Words within cells |
| `compute` | Numbers in place: times, plus, rounded. Formulas stay |
| `sort`, `dedupe` | Rows of a block. The total row stays at the end |
| `total` | A row below a table: sums of the columns that add up, rates worked out from those sums, or averages and the like. The total row of a native table |
| `copy` | Rows that meet a condition, or the largest ones, on a new sheet, with their formulas. Several tables become one list |
| `lookup` | Values of another table for the same item, such as prices for orders, as a new column or in an empty one |
| `delete`, `insert` | Rows (by number or by a condition), columns; `delete` a sheet as well |
| `format` | Number format, font, size, color, bold, fill, alignment, wrapping, borders, column width, or the looks of another range |
| `highlight` | A rule that colors cells: below zero, above, containing, duplicate, empty, largest, a formula |
| `summarize` | A block grouped by one or two columns, on a new sheet or beside it, with formulas that go on working. Of several tables, such as one for each year, each gets a column |
| `chart` | A native chart of a block or of some columns, placed where nothing is |
| `sheet` | A new sheet with a table: headers, rows with formulas, formats, totals, dropdowns |
| `table`, `options`, `view`, `rename` | A native table, a dropdown, frozen rows and filters, a sheet's name |
| `undo` | What the last requests changed, exactly as Undo does. Others may come after it in the same answer |

**Checked before anything is written:** the sheets and ranges are there; formulas are well-formed, call nothing outside the workbook, and don't refer to themselves; nothing is written over cells the model didn't mean, over formulas, into a protected sheet or a pivot table; a filter that hides rows is named. Formulas are worked out here where that is possible (`calc.ts`), so a proposal shows what they will give and an error goes back to the model before it is in the workbook.

**What waits for a click, in Auto-edit too:** deleting what nobody asked to delete, formulas that would become numbers, a label that would become another one, a deleted sheet, changes to a question, figures from nowhere in a sheet of the person's.

A new plan or budget may have example amounts when only the person knows the real ones. They are named as such under the answer.

## Doing and undoing

A connection to Excel carries out a list of small steps in one go (`WorkbookAccess.run`): read cells, read looks, write, style, insert, delete, sort, and add or remove a sheet, table, chart, rule, dropdown or filter. What to do, and how to take it back, is worked out in one place for all of them (`apply.ts`):

- Before cells change, their formulas and the looks that will change are read, and afterwards what Excel made of them. Undo writes the old ones where the new ones still are.
- Texts that Excel would take for numbers or dates, such as 00123, go back as texts.
- Deleted rows and columns come back with their contents and looks. Formulas elsewhere that pointed there have lost their reference by then, so all formulas are compared with those from before and put right.
- A sort is taken back row by row, with what was edited since in its row.
- A new sheet goes again only while nobody has written on it.

| | Pane on a Mac (Office.js) | Window on a Mac | Window and pane on Windows |
| --- | --- | --- | --- |
| Needs | ExcelApi 1.9; older ones keep today's actions | Excel's scripting | Excel's object model |
| Cells | `values`, `formulas`, `numberFormat` | `value2`, `formula` | `Value2`, `Formula` |
| Looks | `getCellProperties` | asked block by block | asked block by block |
| Excel's own Undo | keeps working | is cleared by a script | is cleared by a program |

Every list of steps checks first that the workbook in front is still the one that was read.

## The screen

- The box, the switch, the answers with their changes, **Undo**, **Show changes** and the thought process are those of PowerPoint. The parts are shared, not copied.
- A change shows its place, what it does in words, and the old and new values of the first cells. **Go to cells** selects them.
- "+" has **Reference files…**, **Paste text**, **Selected cells only…**, which sends nothing else, and today's **Formula…** and **Create a table…** with their own cards.

**What is sent:** each request sends the contents of the workbook to the person's model, as far as they fit. The guides and the homepage say so. **Selected cells only…** sends just those.

## Where the code is

- `src/workbook/`: what a workbook is (`types.ts`), addresses and formulas (`refs.ts`, `calc.ts`), what is on a sheet (`profile.ts`), cleaning and grouping (`clean.ts`, `query.ts`), and a workbook in memory for the browser demo and the tests (`memory.ts`).
- `src/agent/book/`: the map, the rules, the changes, doing and undoing, the look at the result, and the turn. What it shares with PowerPoint is in `src/agent/shared/`.
- `src/office/workbook.ts`, `offline/mac/office-mac.js` and `offline/windows/Office.cs`: the connections.

## Left out for now

Pivot tables, macros, queries and links to other files, protecting sheets, comments, pictures, printing. The model gets no picture of a chart. Named ranges are shown and can be used in formulas, but not made.

## Changes during implementation (2026-12-28)

- **Operations are worked out on a draft.** They were to be resolved against the workbook as it was read, all at once. A chart of a column that the same answer adds, or a summary after a cleanup, would have been wrong. Each operation now sees what those before it do.
- **More operations:** another kind or title for a chart that is there, a chart that goes, and a filter that leaves only some rows.
- **The model can look up rows,** in an order and as many as it asks for. Asked which orders cost the most, a small model went round six times with sums alone.
- **A tidy table is said to be tidy.** Asked to clean up a sheet with nothing wrong in it, a small model invented something.
- **Example amounts on a new sheet are named as such** by a note, unless the answer says so itself.
- **A step that Excel refuses halfway is taken back** as far as it went. What can't be taken back at once stays in Undo.
- **A long step goes in parts** to the helpers of the windows, which stop in time and are asked for the rest.
- **A workbook that was saved under another name** is still the same one for Undo.
- **On a Mac, rules other than plain comparisons are formulas** (`=COUNTIF(…)>1` for duplicates): Excel's scripting has no way to make its own kinds.
- **A dropdown takes no other data validation away.** What it would replace couldn't be had back.
- **Totals below a table and copies of rows** are operations of their own. Without them a small model wrote sums into the wrong columns, or a new sheet with nothing but the header.
- **Columns go by their names.** Models count letters badly: a margin came out of cost and staff instead of revenue and cost. A formula says `=([Revenue]-[Cost])/[Revenue]`, and a range `Sales!Revenue`. Both become cells here.
- **What a model forgets in a formula is put right:** the `$` of a range that every row looks into, the format of a date that a formula gives.
- **What is like that already is no error.** An operation that would change nothing is left out, and when nothing else is left the answer says that nothing had to change.
- **Some things are asked about once:** a formula that gives nothing in any row, a rule that colors nothing though the column beside has such values, and an answer to a question that only tells what it is going to do.
- **Rows put in right before the total** go to the end of the table, so that its sums take them in. Totals below a native table belong to it.
- **Rows put between others are rows of the table:** they get its formulas, and the sums take in a new first row.
- **"Only for 2026" is one answer.** When earlier requests made a summary, a copy or a sheet, the same name once more puts the new one in its place, with the chart and the looks that later ones gave it. Where they did anything else, nothing goes by itself. The model may also take something back and make something else at once. What comes after `undo` is worked out on a copy of the workbook without those changes, so in Ask first the whole of it is one proposal. It used to take two or three calls, and a small model didn't manage it.
- **Undo goes back to what was there before the request,** also when the request took something back itself: the earlier changes are made once more, unless the workbook has changed since. Then the answer says so.
- **A wish to know something is a question.** "No colors, I just want to know which month lost money" made a small model delete the other months. The colors go, the answer is given, and anything else waits for a click. To turn down colors, charts or formulas is no longer taken for leave to delete rows.
- **In a total row an average is worked out from the totals.** A new column that divides had the sum of its averages there. Prices have none.
- **A name that no column has is refused,** with the table that has it. Excel wouldn't take the formula, and the cells would show it as text.
- **A sheet may stand beside the cells** (`"sheet":"Orders","columns":["Notes"]`). It was passed over, and the active sheet was meant.
- **A chart or a column that was asked for and isn't there** is asked for once.
- **To add something writes over nothing.** Asked for a column of numbers at the front, a small model wrote them over the dates. Where a request only adds and a change would write over other contents, the model is asked again, and after that the person.
- **`Sales!Revenue` is the column in a formula as well.** It had become a single cell, and every average was wrong without an error.
- **Dates get no number format.** The model had meant the column beside. Where a change goes by letters and the answer speaks of another column, the model is asked once which one it means.
- **Answers count dates and numbers that are texts** as what they say, and tell so. Excel would leave them out, and two months would each be too small.
- **Formulas in cells for texts work.** Excel keeps a formula as a text where the format is Text, without a word. A new column of months had that format, and the summary of it one group for each order. Such cells get a plain format first, and the look at the result notices a formula that stands there as a text.
- **A question gets figures, not a sheet.** When the model would summarize to answer, it is shown that summary instead.
- **Groups that the model looks up come with what they are together.** It added up thirty days in its head.
- **A change that needs one the person left out** is told under the answer. It was dropped without a word.
- **Tables that belong together are put together** (2026-12-29). For three years on three sheets a small model gave three summaries with one name, and only the first was made. They are one summary with a column for each year now, and lists of the same kind become one list. `lookup` brings over what another table has for the same item; models get VLOOKUP wrong.
- **Two labels stay two.** Asked to make the spellings of the regions alike, a small model turned one region into another. Where a label becomes another one of its column that is no spelling, short form or slip of it, the model is asked once, and after that the person.
- **An answer that does harm is worse than one that is incomplete.** Of two attempts the one with fewer operations that can't be made had counted, whatever it did to the workbook.
- **A request that names no cells is about the selected ones.** With revenue and costs selected, "times 10" had changed the staff numbers as well.
- **What was to go on a new sheet goes there.** The model is asked once when no operation makes one.
- **Formulas are taken as they are meant.** A text without quotes beside a comparison gets them, and any other unknown word is refused: Excel would show #NAME?. `2026-03-15` becomes a date; to Excel it is a sum. Quotes and signs such as “ ” and ≥ are written as Excel knows them.
- **A formula about its own cells works in place.** `=ROUND(B2,1)` for B2 was refused, since it goes round in circles. Each cell gets what it gives now, and a formula that is there goes into it. So anything that Excel's functions can do to a cell can be asked for.
- **Tidying never spreads a stray space.** Where most cells said "North " with a space too many, the others got it, too.
- **What an answer claims and nothing did is said under it,** such as duplicates that are still there or a chart that is missing. Of two attempts the one that leaves out less of the request counts.
- **What is said of changes is held against what they come to.** "13.55 is 13.6 now" stood over a formula that gave 14. The result is worked out before anything is written, so the model is told, and corrects the one or the other.
- **Empty cells are filled only on request.** Asked to clean up, a small model copied an example of the prompt and put the note above into 42 empty cells. The person is asked now.
- **A question that the model would sort for is shown that order,** as one that it would summarize for is shown the sums.
- **A column that nobody named isn't written over without a question,** also when the model puts its own columns right. Asked to work out the end dates, a small model wrote them over the states, and first names over the amounts.
- **A formula for a range that takes in the column's name** goes into its own row as well. The range began with the values, and the formula took the row above.
- **"How many are open? Put that below" is a request,** and not only a question.
- **A single figure is no column, and numbers of other sheets are referred to,** not written out. The model is asked once in both cases.
- **The names of columns work in any cell of the sheet.** `=SUM([Units])` below or beside a table had been refused.
- **A column may be called like what it marks,** such as Late with "late" in some rows. The whole table had lost its names by that.

## What real Excel does otherwise

On 2026-12-30 the separate window was tried with Excel 16.115.2 for Mac, on new, unsaved workbooks and with answers written beforehand: every step held against the workbook in memory, a conversation of nine requests about 400 rows, one of seven about a native table, all kinds of charts, rules, dropdowns and filters, and five requests about 20,000 rows. Everything that was undone was as before: values, formulas, formats, fonts, fills and lines. What had to change:

- **Excel makes and deletes little for a script.** Tables, charts and rules are made by the names that scripting has for them. Deleting anything, adding a series to a chart and saying where a sheet goes only work from AppleScript, so the helper runs a line of it for these.
- **Looks are read from the XML that Excel writes of a range.** Asked for one thing after the other, it says of cells that differ that they aren't bold, aren't italic and don't wrap, and tells the lines of the last one. A heading had been read as not bold. The XML is exact, and takes 0.2 seconds for 200,000 cells. Its large numbers are wrong, so values never come from it.
- **An error is an empty text there,** and had been read as an empty cell. It is told by the XML now.
- **`$` is the currency of the computer.** On a Mac set to China `$#,##0.00` shows ¥, so dollars would have become yuan. Formats with a dollar are written as `[$$-409]`, and what is read has the sign that is shown. This holds for all connections.
- **The total row of a native table is put in, not filled in.** What is below moves down, however much room there is, and moves back up when the row goes. The app had made room itself, and would have been off by one row below the table.
- **A native table grows over what is written next to it, and fills a formula down its column.** Both habits pause while steps are carried out.
- **Excel gives headings to columns without one,** which would have stayed after an undo. The heading is written before the table grows. The total of a new column is written on its own, since Excel leaves it empty otherwise.
- **Formulas that fill several cells** such as `=UNIQUE(A2:A9)` need the newer way of writing them, in both separate windows. In the older one they give their first value only.
- **Cells that only look like something aren't contents.** A row that had been formatted once counted as one that somebody had added, and formulas came back one row too long.
- **Each question takes 16 milliseconds.** Cleaning 5,000 scattered cells took 84 seconds, near the limit of a helper. They go over together now, in about one. Texts that look different in parts, formulas and errors in between stay untouched.
- **Font sizes are whole numbers** over this connection, so the app rounds them there.

Untried: the pane inside Excel, Windows, and a large model.
