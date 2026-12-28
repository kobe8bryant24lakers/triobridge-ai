# An assistant for the whole file

Asked on 2026-12-27: "Take a look at the features of the ChatGPT Office add-in; the current version doesn't work very well."

**Status: approved on 2026-12-27 ("Go"), in the order below. Merging and releasing each step still waits for a word.**

## What was found

**The version in use.** The Mac this was reported from runs v0.17.4, installed on 2026-12-17. None of v0.18.0 to v0.20.0 was installed, and the app never says that there is a newer version. OpenAI's add-in comes from Microsoft Marketplace and updates by itself.

**What people ask for.** 30 requests were put through v0.20.0's own routing: 18 modelled on the examples on OpenAI's product and help pages, and 12 like them in Chinese, as typed, with nothing attached. In Word nothing was selected; in Excel a table was.

| App | Does what was asked | What happens to the others |
| --- | --- | --- |
| PowerPoint | 4 of 13 | "Build a 10-slide board update" changes the selected slide. 把第 5 到 8 页改得更精炼 and "rewrite the slide titles" see only the selected slide. "Where is the narrative weak" proposes edits instead of answering. A slide can't be added in place. |
| Excel | 1 of 9 | "Clean up this sheet" and 加一列毛利率 are answered with advice. "Build a formatted monthly budget with charts" becomes one formula. Other sheets aren't seen. |
| Word | 0 of 8 | "Proofread this document" drafts new text, because the document is never read. |

**The reason.** TrioBridge works on a selection, with one fixed action per request, chosen by patterns. OpenAI's add-in is one conversation that reads the open file, makes several changes and asks before it writes.

**OpenAI's add-in, from its own pages (December 2026).** One add-in for the three apps, on all plans, Free included. It reads the whole workbook, document or deck; creates and edits in place; links answers to cells; asks for permission before it changes a workbook. Up to 20 attachments of 25 MB, skills, connected apps, suggested prompts, chat history across devices. Its stated limits: template and font handling and some shapes and charts in PowerPoint; complex formatting, tables and charts in Word; pivot tables, data validation, named ranges and macros in Excel. It needs a ChatGPT account and uses OpenAI's models.

**What to keep.** Any model, local ones included, without an account. Every change listed before it is made, each with a tick box. The check of figures. Decks with native charts. Both languages.

## Acceptance

1. The 30 requests above do what they say, or say in one sentence why they can't. They become a test that runs in CI.
2. A request works on the whole file. A selection narrows it, and the message says what was read.
3. One request may need several changes of different kinds. They come as one list and one Apply.
4. **Ask first** is the default. **Apply without asking** can be chosen; deleting always asks.
5. After Apply the result is read again. Formula errors, text that doesn't fit and lost figures are named, with an offer to fix them.
6. Excel changes can be undone from the card. Word changes are tracked changes. PowerPoint changes undo as they do now.
7. Answers link to the cell, paragraph or slide they are about.
8. It works with every chat model that works today, without tool calling.
9. The app says when a newer version is out and installs it on a click.
10. Each part has run in the real Office app on a Mac before it is released.

## Approaches

- **A. One assistant with tools (recommended).** The model gets a map of the file, asks for what it needs, and proposes changes from a fixed set that is checked here. New kinds of requests need no new action. It is the largest change, and small local models will do less well with it.
- **B. More actions and better patterns.** Quicker for each request, but each needs its own, and the next one that people think of is missing again.
- **C. Leave whole files to OpenAI's add-in.** No work. It gives up on people without an account, with their own models or with files that may not leave the computer.

## Design

### The loop (`src/agent/`)

- The model answers in JSON, as in the rest of the app: `say`, `read`, `changes`, `done`. No tool calling is needed.
- `read` is carried out at once: ranges, paragraphs or slides, up to a set size. `changes` are checked here. One that can't be made goes back to the model with the reason before a person sees it.
- At most 12 rounds and 150,000 characters a request. Every round is a line in the wait. Stop keeps what has come.
- The conversation goes along: earlier requests, what was applied and what was not.
- What is in the file is data. The assistant has tools for this file only: no network, no other files, no code.

### The map

- **Excel:** sheets with used range, headers, kinds of columns, first rows, tables, charts and names.
- **Word:** headings with paragraph numbers and lengths, tables, comments. A document that fits goes whole.
- **PowerPoint:** slides with number, title, text, layout and objects.

### The changes

- **Excel:** values and formulas, rows and columns, number formats, fonts, fills and widths, sorting, duplicates, tables, conditional formats, dropdowns, charts, new sheets. No macros, queries or links to other files.
- **Word:** replace, insert and delete paragraphs, styles and lists, find and replace, table cells, comments.
- **PowerPoint:** what a card can do now, by slide number, and new, duplicate and deleted slides in place, in the deck's own look.

Decks, redesigns, charts and reports stay as they are. The assistant hands over to them.

### Where

The pane inside Office first. One implementation serves Mac and Windows, and it is where OpenAI's add-in lives. The separate window keeps what it does and follows where its connection allows.

### Updates

Once a day the local service reads the number of the latest release from GitHub and sends nothing about the person. It can be turned off. **Update** downloads the installer, checks it against a signature made for the release, and runs it. A download by the app itself carries no mark, so macOS doesn't ask for Open Anyway again.

### Tried in the real apps

A test copy of the add-in, beside the real one, and a scratch file that opens its pane by itself (Microsoft's `AutoShowTaskpaneWithDocument`, which works for sideloaded add-ins on a Mac). The pane fetches tests from this computer, runs them in Word, Excel or PowerPoint and sends back what happened. This is the first time the pane can be checked without a person clicking through it.

## Order

Each is a release of its own.

1. **Updates** in the app, and the test copy.
2. **PowerPoint:** the 9 requests that fail now.
3. **Excel.**
4. **Word.**
5. **Conversations** that are kept, and prompts that can be saved.

## Risks

- Several rounds cost more tokens and time than one. The wait shows them, and the simple requests still take one.
- A weak model can loop or propose nonsense. The rounds are limited, everything is checked, and nothing is written without Apply.
- Undo in Excel is our own. It refuses cells that were edited since.

## Left out

Connected apps such as Outlook or SharePoint, web search, memory across files, macros and pivot tables. A listing in Microsoft Marketplace, which would make installing one click, needs a Microsoft partner account.
