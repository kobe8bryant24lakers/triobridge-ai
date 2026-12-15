# One Assistant Box, Phase 3 (Chat in the thread) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Questions are answered in the box's thread in Word, Excel and PowerPoint. Follow-ups keep the conversation, a 对话 (*Chat*) action asks without reading the document, and the Chat page goes.

**Architecture:**
- An *answer* is a run whose task is `ask` or the new `chat` (`isAnswer`). Its prompt depends only on what was sent:
  - content read or pasted: the app's ask prompt from `tasks.ts`, unchanged;
  - nothing: the *general path* in `src/core/conversation.ts`, which holds Chat's guidance rewritten for the box.
- `chat` is `ask` that never reads the selection. Pasted text, which the person adds, still goes.
- A follow-up (the `followup` action, 追问) is a new run of the same task. It carries `history: AskTurn[]`: whole earlier pairs, at most 7 and 100,000 characters, newest kept. They sit between the system prompt and the new question. Earlier reads aren't sent again.
- Finished answers stay open in the thread (`FrozenAnswer`), not one-line summaries.
- PowerPoint gains `ask`. Auto routes a question there only where the request used to fall through to `slides`. It reads the selected text, else the selected slides' text (`slidesText`), else nothing.
- The Chat page, `Conversation.tsx`, its styles and `replyToConversation` go.

**Tech Stack:** TypeScript 7, React 19, Vite 8, Vitest 4 with Testing Library, Playwright 1.65 (Chromium and WebKit), Office.js.

**Spec:** `docs/superpowers/specs/2026-12-13-one-assistant-box-design.md` (section "Phase 3: Chat in the thread")

## Global Constraints

- **Branch:** `feat/one-box-chat`, based on `origin/main` (88683e6).
- **Language:**
  - every UI string goes through `t('中文', 'English')`;
  - Chinese is the default;
  - bridge error strings stay Chinese and are translated by `uiMessage()`.
- **Widths:** pane 320–480px with no horizontal scrolling at 320/360px; desktop window from 960px; the thread column is at most 760px.
- **Build target:** `es2020`, `safari15`. No new runtime dependencies. No regex lookbehind, `Array.prototype.at`, `Object.hasOwn` or `structuredClone`.
- **Unchanged code:**
  - every `instruction` in `TASKS`, the ask prompt (today `wordAskTask().instruction`), and `buildMessages`;
  - the parsers, every Office write, and the PowerPoint card components.
  - Excel's `ask` entry changes only its label, description and `needsSource`.
- **Reads:**
  - nothing reads before Send;
  - `chat` never calls `readSelection`, `formulaTarget` or a slide read, and neither do its follow-ups;
  - the sent message shows what was read, and a follow-up's message also shows how many earlier pairs went with it.
- **Writes:** an answer never offers 替换选区 (*Replace selection*).
- **Limits:**
  - a question: at most 4,000 characters (`MAX_INSTRUCTION_LENGTH`);
  - an answer: at most 100,000 characters (`MAX_ANSWER_LENGTH`), with Chat's message;
  - history: at most 7 pairs (`MAX_ASK_HISTORY_PAIRS`) and 100,000 characters (`MAX_HISTORY_LENGTH`), so a request stays within Chat's 150,000.
- **Packaged app:** `<h1 id="page-title-work">` and its names stay. `offline/verify-ui.mjs` and `tests/installer-ui-check.test.tsx` are untouched and pass.
- **Commits:** end every commit message with the Co-Authored-By trailer the session's attribution gives. No model identifiers in commits, docs or code.
- **Per-task gate:**
  - `npm test`, plus the Playwright specs the task names (run with `--trace off --project=chromium`);
  - before the PR: the full Playwright run in both browsers, `npm run test:pages`, `npm run format:check` and the offline UI build.

## Review Focus

1. **A follow-up after the selection is gone.** In Word, ask about a selection, then follow up with nothing selected. The follow-up takes the general path with the earlier pair, sends no document text, and its chip says 含前 1 轮问答. Test (Task 5): `a follow-up with nothing selected goes on the general path with the earlier pair`.
2. **An answer writing over the selection.** In every app an answer's main action is Copy, and Word also offers Insert at cursor. It never offers Replace selection, including for a PowerPoint answer about selected slide text. Test (Task 1): `answers offer Copy and never Replace selection, in every app`.
3. **对话 reading anything.** With a selection, a formula target and slides all available, 对话, its follow-up and 换成 对话 never call a read. Tests (Tasks 4 and 5): `对话 never reads, and neither does a redo as 对话`, `a 对话 follow-up never reads`.
4. **History size.** Thirty long pairs keep the newest whole pairs within 7 and 100,000 characters. The newest pair is kept even when it alone is over the limit, and the chip counts exactly the pairs sent. Tests (Tasks 2 and 5): `nextHistory keeps the newest whole pairs within 7 and 100,000 characters`, `the chip counts exactly the pairs sent`.
5. **PowerPoint with nothing readable.** No text and no slides selected, or an Office that can't read slides: the question is answered on the general path, with no error under the message. Test (Task 3): `a PowerPoint question with nothing readable is answered generally, without an error`.

---

### Task 1: Ask in every app

**Files:**
- Modify: `src/core/intent.ts`, `src/core/tasks.ts`, `src/components/assistant/result-meta.ts`, `src/components/assistant/ResultCard.tsx`, `src/office/demo.ts` (import rename only)
- Test: `tests/intent.test.ts`, `tests/assistant-result-meta.test.ts` (or the existing test of `writeOptions`; create it if none), `tests/assistant-send.test.tsx`

**Interfaces:**
- Produces:
  - `askTask(): TaskSpec` (renamed from `wordAskTask`; same fields);
  - `isAnswer(task: Pick<TaskSpec, 'id'>): boolean`, true for `ask` and `chat`;
  - `assistantTasks('powerpoint')` ends with `ask`;
  - Excel's `ask` is labelled 提问 / Ask, with `needsSource: false`;
  - `chooseTask('powerpoint', question, { selection: false, files: false })` gives `{ taskId: 'ask', reason: 'question' }`.

- [ ] **Step 1: Write the failing tests**
  - `tests/intent.test.ts`, PowerPoint:
    - `answers questions: %s` over `这页讲清楚了吗？`, `这份 PPT 还缺什么？`, `怎样让这页更有说服力？`, `为什么这页看起来很乱？`, `how can I improve this slide?`, `what's missing from this deck?`, `Is the story clear?`. Each gives `{ taskId: 'ask', reason: 'question' }`.
    - `job words win over a question: %s → %s` over `能帮我做一份季度汇报 PPT 吗？` → `deck`, `这页的要点是什么？` → `organize`, `能帮我把这段改写得更正式吗？` → `rewrite`.
    - `a question with files attached still makes a deck`: `这些资料讲了什么？` with files → `{ taskId: 'deck', reason: 'files' }`.
    - `requests that aren't questions still change the selected slides`: `标题改短一点` → `slides`.
  - `tests/intent.test.ts`, new `describe("Chat's suggestions, typed into the box")`. It is a characterization table, one row per suggestion in each language, with its Word, Excel and PowerPoint task. Run it, record what Auto does, and keep the rows as the record. The spec says they live behind the 对话… starter.
  - `tests/intent.test.ts`, task lists:
    - `adds Ask to Word and PowerPoint, and Excel's Ask takes any question`: PowerPoint's ids end with `ask`.
    - Excel's `ask` has `label` 提问, `needsSource: false`, and an `instruction` that still contains `只根据给定表格回答`.
    - `isAnswer` is true for `ask` and `chat`, and false for `rewrite` and `explain`.
  - `answers offer Copy and never Replace selection, in every app`: `writeOptions(askTask(), bridge, snapshotWithReplace)` for Word, Excel and PowerPoint bridges whose capabilities include `replace`. In each, `primary` is undefined and `copyPrimary` is true. Word's `insert` is true.
  - `tests/assistant-send.test.tsx`: the Excel question test expects the tag 提问 instead of 表格问答. A new test, `answers render formatted in every app`, makes an Excel answer `## 结论\n\n华东最高` render a `heading` named 结论 inside the 回答 region.
- [ ] **Step 2: Run and see them fail.** Run `npx vitest run tests/intent.test.ts tests/assistant-result-meta.test.ts tests/assistant-send.test.tsx`. Expected: the PowerPoint questions get `slides`, `isAnswer` and `askTask` aren't defined, Excel shows 表格问答, a PowerPoint `writeOptions` offers `replace`, and the Excel answer renders in a `<pre>`.
- [ ] **Step 3: Implement**
  - `intent.ts`: in `choosePowerPointTask`, after the files rule and before the default, add `if (isQuestion(request)) return { taskId: 'ask', reason: 'question' };`. Update the comment.
  - `tasks.ts`:
    - rename `wordAskTask` to `askTask`, and update its imports;
    - add `isAnswer`;
    - `assistantTasks`: Word `[...TASKS.word, askTask()]`, PowerPoint `[...TASKS.powerpoint, askTask()]`;
    - Excel's `ask` entry: label `t('提问', 'Ask')`, description `t('针对选中的数据提问，或问任何问题。', 'Ask about the selected data, or ask anything.')`, `needsSource: false`.
  - `result-meta.ts`:
    - `writeOptions`: `const answer = isAnswer(task)`;
    - `resultTitle`: `host === 'excel' || isAnswer(task)`;
    - `taskPlaceholder('ask', 'powerpoint')`: `t('例如：这页讲清楚了吗？', 'Example: Is this slide clear?')`.
  - `ResultCard.tsx`: render `WordTextPreview` when `(host === 'word' || isAnswer(task)) && task.output === 'text'`.
- [ ] **Step 4: Run the tests above, then `npm test`.** Expected: PASS. Fix any other test that named 表格问答 or Excel's old task list.
- [ ] **Step 5: Commit:** "Ask in every app: PowerPoint questions, Excel's Ask without a selection, answers that never replace".

### Task 2: The general path

**Files:**
- Modify: `src/core/conversation.ts`
- Test: `tests/conversation.test.ts`

**Interfaces:**
- Produces, from `src/core/conversation.ts`:
  - `interface AskTurn { question: string; answer: string }`;
  - `MAX_ASK_HISTORY_PAIRS = 7`, `MAX_HISTORY_LENGTH = 100_000`, `MAX_ANSWER_LENGTH = 100_000`;
  - `generalInstruction(host: HostKind, language?: UiLanguage): string`: Chat's guidance, rewritten for the box, ending with the app's name;
  - `generalMessages(host: HostKind, question: string, history?: readonly AskTurn[], language?: UiLanguage): ChatMessage[]`: `[system, ...pairs, user]`. It throws Chat's localized errors for an empty question and one over 4,000 characters;
  - `withHistory(base: readonly ChatMessage[], history?: readonly AskTurn[]): ChatMessage[]`: puts the pairs, as user and assistant messages, between `base[0]` (system) and `base[1]` (the request). With no history it returns `base` unchanged;
  - `nextHistory(history: readonly AskTurn[], turn: AskTurn): AskTurn[]`: appends `turn`, then keeps the newest whole pairs within 7 and 100,000 characters (question plus answer). The newest pair is always kept, and the input isn't mutated;
  - `checkAnswer(answer: string): string`: returns the answer, or throws `ModelError(t('回答超过 100,000 字符，请缩小问题范围后重试。', 'The reply exceeds 100,000 characters. Narrow your question and try again.'), 'response')`.
- Keeps, until Task 6, `buildConversationMessages` and `replyToConversation` (Chat still mounts). They now use `generalInstruction`.

- [ ] **Step 1: Write the failing tests** in `tests/conversation.test.ts`. Replace the guidance tests:
  - `describes the box's pages and language button, and no Chat page`:
    - zh contains 「设置」, 「指南」, 文A and 返回工作台;
    - en contains Settings, Guide and the 文A button;
    - neither contains 对话模式, "Chat page", 「对话」「设置」 or "separate histories".
  - `says nothing from the document was read for this question, and nothing is written without a click`: assert the exact phrases you write.
  - `describes asking in the box: with a selection, without one, 对话 and follow-ups`: contains 对话, 追问 / Chat, Follow up, and Excel's 提问 rather than 表格问答.
  - Keep: `knows that sending a deck request shows the slide plan, which then builds the deck` and `describes PowerPoint's box: a deck, the selected slides and More tools`.
  - `ends with the current app's name`: zh `当前 Office 应用: PowerPoint`.
  - New:
    - `generalMessages sends the guidance, the earlier pairs, then the question`;
    - `generalMessages refuses an empty question or one over 4,000 characters` (zh and en messages);
    - `withHistory puts the pairs between the system prompt and the request`;
    - `withHistory leaves a request without history as it was`;
    - `nextHistory keeps the newest whole pairs within 7 and 100,000 characters`, with thirty pairs of 20,000 characters each, and seven short pairs plus one;
    - `nextHistory keeps the newest pair even when it alone is over the limit`;
    - `nextHistory doesn't change the history it was given`;
    - `checkAnswer refuses an answer over 100,000 characters`.
- [ ] **Step 2: Run and see them fail.** Run `npx vitest run tests/conversation.test.ts`. Expected: FAIL, because the exports don't exist and the guidance still names Chat.
- [ ] **Step 3: Implement.** Rewrite the instruction as `generalInstruction` in both languages. Keep Chat's verified facts (model settings, the shared edition, Word and Excel, Excel, PowerPoint, decks, presentation planning). Then change:
  - the opening: the assistant in the box answers questions about the plugin, helps plan presentations, and answers anything else;
  - the framing: nothing from the document was read for this question, so never claim to have read or changed it. To change the document, select it and send the request in the box. Nothing is written until a write button is clicked;
  - the navigation: the pane opens on the box. The ⋯ menu, or the top bar from 960px, holds 设置 (Model Settings) and 指南 (User Guide), and 返回工作台 comes back;
  - asking: with something selected, a question is answered from it. Without anything, it's answered directly. 对话 never reads. 追问 continues with the earlier questions and answers;
  - Excel: 提问, not 表格问答. Drop "Chat and the Workbench keep separate histories";
  - the closing: older pairs may be left out.

  Then add the functions above. `buildConversationMessages` calls `generalInstruction`.
- [ ] **Step 4: Run `npx vitest run tests/conversation.test.ts`, then `npm test`.** Expected: PASS.
- [ ] **Step 5: Commit:** "Rewrite Chat's guidance as the box's general path, with history and limits".

### Task 3: Answers in the box

**Files:**
- Modify: `src/components/assistant/Assistant.tsx`, `src/components/assistant/powerpoint/read.ts`, `src/office/demo.ts`
- Test: `tests/assistant-answer.test.tsx` (new), `tests/intent.test.ts` (demo answers), and the existing test of `read.ts` (create `tests/assistant-powerpoint-read.test.ts` if none)

**Interfaces:**
- Consumes: `isAnswer`, `askTask` (Task 1); `generalMessages` and `checkAnswer` (Task 2).
- Produces: `slidesText(snapshot: PresentationSnapshot): string` in `powerpoint/read.ts`. For each slide, in order:
  - a line `t(`第 ${index + 1} 页`, `Slide ${index + 1}`)` plus `：title` (zh) or `: title` (en) when the slide has a title;
  - then each shape's trimmed text, skipping empty text and text equal to the title;
  - slides are separated by a blank line.

- [ ] **Step 1: Write the failing tests** in `tests/assistant-answer.test.tsx`, with the `renderAssistant` and `officeWord` helpers of `assistant-send.test.tsx` and Office-mode bridges:
  - `a Word question about a selection uses the ask prompt and shows what was read`: the system message is `askTask().instruction`, and the chip reads `选区 · N 字`.
  - `a question with nothing read goes on the general path: no document text, the guidance sent`: Word's `readSelection` rejects `NO_SELECTION`. The system message equals `generalInstruction('word')`, the last message is the question, and nothing shows under the message.
  - `Excel answers without a selection`: `readSelection` rejects `EMPTY_RANGE`. The model is called on the general path, and the card 回答 shows.
  - `an Excel question about the selected range keeps Excel's table prompt`: the system message contains `只根据给定表格回答`.
  - `a PowerPoint question reads the selected text`: the chip reads `选区 · N 字`.
  - `with slides selected and no text, a PowerPoint question reads the slides' text`:
    - `readSelection` rejects `NO_TEXT_SELECTION`, and `presentation.read` gives one slide titled 季度回顾 with two text shapes;
    - the chip reads `选中的 1 页 · 2 个对象`, and the source has `第 1 页：季度回顾`;
    - no read error shows.
  - `a PowerPoint question with nothing readable is answered generally, without an error`: two cases, a `presentation.read` with no slides and `capabilities.read: false`. Each takes the general path with no error under the message.
  - `an answer over 100,000 characters is refused, with Retry`: the card shows Chat's message and 重试.
  - `tests/assistant-powerpoint-read.test.ts`, `slidesText lists each slide's number, title and text, skipping the title's repeat`, in zh and en.
  - `tests/intent.test.ts`, `the demo answers PowerPoint questions about its slides, and general questions with a sample`:
    - `demoComplete(askTask(), source, '这页讲清楚了吗？', signal, 'basic', 'powerpoint')` doesn't contain 华东;
    - `demoComplete(askTask(), '', '这个插件怎么用？', signal, 'basic', 'word')` says it's a fixed demo answer.
- [ ] **Step 2: Run and see them fail.** Run `npx vitest run tests/assistant-answer.test.tsx tests/assistant-powerpoint-read.test.ts tests/intent.test.ts`. Expected: FAIL, because the ask prompt is used with nothing read, PowerPoint shows a read error, there's no `slidesText`, and there's no cap.
- [ ] **Step 3: Implement**
  - `read.ts`: add `slidesText`.
  - `Assistant.send`:
    - when `host === 'powerpoint'`, the task is `ask`, nothing was read, and the text read failed as a text-read error (`noText`), call `readSlides(bridge.presentation, words)` if `bridge.presentation?.capabilities.read`;
    - on success, `source = slidesText(read)` and `context = { label: () => slidesLabel(read), text: source }`;
    - either way, clear the text read's error: a question doesn't need one.
  - `Assistant.generate`:
    - `const general = isAnswer(run.task) && !run.source.trim()`;
    - `textMessages = general ? generalMessages(bridge.host, run.instruction) : buildMessages(…)`;
    - after the reply, `if (isAnswer(run.task)) checkAnswer(kept)` before `setResult`.
  - `demo.ts`:
    - an answer with no source returns a fixed sample: `t('演示回答\n\n这是演示模型的固定回答，未调用 AI。连接你的模型后，这里会直接回答问题，也能解答插件怎么用。', 'Demo answer\n\nThis is a fixed answer from the demo model. No model was called. Connect your model for real answers, including how to use this add-in.')`;
    - a PowerPoint `ask` with a source returns a short slide answer that names the demo.
- [ ] **Step 4: Run the tests above, then `npm test`.** Expected: PASS.
- [ ] **Step 5: Commit:** "Answer questions in the box: the general path when nothing is read, PowerPoint's slides".

### Task 4: 对话, the action that never reads

**Files:**
- Modify: `src/core/tasks.ts`, `src/components/assistant/Starters.tsx`, `src/components/assistant/result-meta.ts`, `src/components/assistant/Assistant.tsx`
- Test: `tests/assistant-answer.test.tsx`, `tests/intent.test.ts`, `tests/assistant-shell.test.tsx`

**Interfaces:**
- Produces:
  - `chatTask(): TaskSpec` = `{ ...askTask(), id: 'chat', label: t('对话', 'Chat'), description: t('不读取文档，直接回答问题', 'Answers without reading the document') }`;
  - `assistantTasks(host)` ends with `chat` in every app.
  - Its `instruction` is the ask prompt, so text pasted with 对话 is answered from the paste.

- [ ] **Step 1: Write the failing tests**
  - `对话 never reads, and neither does a redo as 对话`:
    - Excel, with `readSelection` and `formulaTarget` spies, then Word and PowerPoint with a `presentation.read` spy;
    - pin 对话 from the action menu and send. No read is called; the system message is `generalInstruction(host)`; the tag reads 对话;
    - then 换成 对话 on a live 提问 run doesn't read either.
  - `the 对话… starter pins 对话 with its example`:
    - in each app the starter 对话… (description 不读取文档，直接回答问题) sets 操作：对话;
    - the placeholder is 例如：这个插件怎么用？ (Word and Excel) or 例如：帮我梳理一份 PPT 的思路 (PowerPoint).
  - `对话 with pasted text answers from the paste`: the chip reads 粘贴的文字 · N 字, and the system message is the ask prompt.
  - `tests/intent.test.ts`: the task lists end with `chat` in all three apps.
  - `tests/assistant-shell.test.tsx`: the action menu's entries include 对话.
- [ ] **Step 2: Run and see them fail.** Run `npx vitest run tests/assistant-answer.test.tsx tests/intent.test.ts tests/assistant-shell.test.tsx`. Expected: FAIL, because 对话 doesn't exist.
- [ ] **Step 3: Implement**
  - `chatTask` and the lists.
  - The starter `{ taskId: 'chat', send: false, label: t('对话…', 'Chat…') }`, last in each app.
  - `taskPlaceholder('chat', host)`.
  - In `send`, `readsSelection` is false for `chat`; the PowerPoint slide read applies to `ask` only.
- [ ] **Step 4: Run the tests above, then `npm test`, then `npx playwright test tests/e2e/shell-layout.spec.ts --trace off --project=chromium`.** Expected: PASS. The extra starter fits 300–420px.
- [ ] **Step 5: Commit:** "Add 对话, which answers without reading the document".

### Task 5: Follow-ups

**Files:**
- Modify: `src/components/assistant/run.ts`, `src/components/assistant/RunMessages.tsx`, `src/components/assistant/Assistant.tsx`, `src/components/assistant/assistant.css`
- Test: `tests/assistant-followup.test.tsx` (new)

**Interfaces:**
- Consumes: `nextHistory` and `withHistory` (Task 2); `isAnswer` (Task 1).
- Produces:
  - `Run.history?: AskTurn[]`, the pairs this run sends;
  - `FrozenRun.answer?: boolean`;
  - `historyLabel(count: number): string` in `run.ts`: `t(`含前 ${count} 轮问答`, `With ${count} earlier Q&A${count === 1 ? '' : 's'}`)`;
  - `FrozenAnswer({ run })` in `RunMessages.tsx`: a `group` named by the run's title (回答), showing `WordTextPreview` of `run.text` with Copy and its copied status, as `FrozenSummary` has.
  - The action `followup` (追问 / *Follow up*) replaces 修改结果 while the live card is an answer with a result. It's the default until the answer is written. Its placeholder is `t('继续提问，例如：举个例子', 'Ask a follow-up, e.g. give an example')`.

- [ ] **Step 1: Write the failing tests** in `tests/assistant-followup.test.tsx`:
  - `after an answer, Send asks a follow-up with the earlier pair`:
    - Word with a selection: ask Q1, answer A1, then type Q2;
    - the 2nd call's messages are `[system, {user: Q1}, {assistant: A1}, user(request JSON with Q2)]`;
    - the pill shows 操作：追问 before Send; the message's tag is 追问, with the chip 含前 1 轮问答.
  - `earlier answers stay open in the thread, with Copy`: after the follow-up, A1's text shows in a group named 回答, not 回答 · 未使用.
  - `a follow-up with nothing selected goes on the general path with the earlier pair`.
  - `the chip counts exactly the pairs sent`: three follow-ups; the third's chip is 含前 3 轮问答, and its call carries 3 pairs.
  - `a 对话 follow-up never reads`.
  - `Stop and Retry on a follow-up resend the same history`.
  - `New conversation clears the chain`: the next question carries no pairs.
  - `换成… on a follow-up runs fresh, without the history`.
  - `inserting an answer turns the default back to 自动`.
  - `the demo model answers follow-ups too`.
  - `the follow-up's tag and chip follow a language switch`.
- [ ] **Step 2: Run and see them fail.** Run `npx vitest run tests/assistant-followup.test.tsx`. Expected: FAIL, because the reply runs 修改结果 and the earlier answer collapses.
- [ ] **Step 3: Implement**
  - `run.ts`: the fields and `historyLabel`.
  - `Assistant`, actions and default: an answer with a result offers `{ id: 'followup', label: t('追问', 'Follow up') }` in 修改结果's place, and `default` resolves to it until written.
  - `Assistant.send`, when the choice is `followup`:
    - take the live answer's task (from `tasks`, by id) and `nextHistory(live.history ?? [], { question: live.instruction, answer: reviewed })`, then read as any request does;
    - the run gets `history`, and its message gets the tag 追问 and `detail: () => historyLabel(history.length)`;
    - with no live answer, return.
  - `Assistant.generate`: `general ? generalMessages(host, run.instruction, run.history) : withHistory(buildMessages(…), run.history)`.
  - `freezeLive` sets `answer: isAnswer(task)`, and the thread renders `FrozenAnswer` for answers.
  - CSS: a frozen answer reads like the card's text, with no horizontal overflow at 320px.
- [ ] **Step 4: Run the test file, then `npm test`.** Expected: PASS.
- [ ] **Step 5: Commit:** "Follow up on an answer with the earlier questions and answers".

### Task 6: The Chat page goes

**Files:**
- Delete: `src/components/Conversation.tsx`, `tests/conversation-ui.test.tsx`, `tests/assistant-chat-visit.test.tsx`
- Create: `tests/assistant-settings-visit.test.tsx`, ported from the Chat visit
- Modify:
  - `src/shell/AppHeader.tsx`, `src/App.tsx`, `src/styles.css` (the `.conversation-*` rules), `src/shell/ModelMenu.tsx` (comment), `src/core/conversation.ts`;
  - `tests/conversation.test.ts`, `tests/shell.test.tsx`, `tests/page-focus.test.tsx`, `tests/app.test.tsx`, `tests/helpers/shell.ts`;
  - `tests/e2e/shell-helpers.ts`, `tests/e2e/pages-layout.spec.ts`, `tests/e2e/shell-layout.spec.ts`.

**Interfaces:**
- `Page = 'work' | 'settings' | 'help'`.
- `conversation.ts` loses `buildConversationMessages`, `replyToConversation`, `ConversationTurn` and the `MAX_CONVERSATION_*` constants.

- [ ] **Step 1: Write the failing tests**
  - `tests/shell.test.tsx`: `the navigation lists Settings and Guide, and no Chat`, in both languages, in the pane menu and the top bar.
  - `tests/assistant-settings-visit.test.tsx`: `keeps the thread, the live answer and the typed follow-up across a visit to Settings`.
- [ ] **Step 2: Run and see them fail.** Run `npx vitest run tests/shell.test.tsx tests/assistant-settings-visit.test.tsx`. Expected: FAIL, because 对话模式 is still listed.
- [ ] **Step 3: Implement**
  - Remove the page: `PAGES`, `Page`, the `MessageCircle` import, `Conversation`, `conversationBusy`, the styles and the old exports.
  - Delete Chat's tests. Before deleting, check each `conversation-ui` case against Tasks 3–5's tests and the box's existing ones; port any case not yet covered.
  - Update `page-focus`, `app` and the helpers' comments.
  - E2e:
    - `pages-layout`: its `chat()` helper asks in the box (`send` from `shell-helpers`) and waits for each 回答;
    - its 320px "newest answer clears the pinned input" checks move to the box's answers, with `.assistant-*` selectors;
    - "buttons on every page are Office-sized" measures the box's Send;
    - drop Chat from the heading-focus list, and retire "chat keeps no bubbles" unless its check applies to the box's thread;
    - `shell-layout`: drop Chat from the navigation lists, and port "the chat input stays pinned and a long answer starts in view" and "returning to the chat restores where you were reading" to the box and the work page, or retire each where an existing box test already covers it. Record which in the ledger.
- [ ] **Step 4: Run `npm test`, then `npx playwright test tests/e2e/pages-layout.spec.ts tests/e2e/shell-layout.spec.ts --trace off --project=chromium`.** Expected: PASS. `tests/installer-ui-check.test.tsx` passes untouched.
- [ ] **Step 5: Commit:** "Remove the Chat page: questions live in the box".

### Task 7: Docs

**Files:**
- Modify: `src/components/GuidePage.tsx`, `PRODUCT.md`, `CHANGELOG.md`
- Test: `tests/guide-page.test.tsx`

- [ ] **Step 1: Write the failing test:** `the guide explains asking, 对话 and follow-ups`, in zh and en.
- [ ] **Step 2: Run and see it fail.** Run `npx vitest run tests/guide-page.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Write**
  - `GuidePage`, a step between 提供上下文 and 检查后写入. Ask in the box: with something selected the answer comes from it, and the message shows what was read. With nothing selected, the box answers directly, including how to use the plugin. 对话 never reads the document, and typing after an answer asks a follow-up with the earlier questions and answers.
  - `PRODUCT.md`: the same in its terms, and Excel's 表格问答 becomes 提问.
  - `CHANGELOG.md`, Unreleased, in English and 简体中文:
    - a bullet "Chat moves into the request box", with its sub-points: questions with or without a selection, 对话, follow-ups, and PowerPoint questions;
    - "visit Settings, Chat or the Guide" becomes "Settings or the Guide".
  - The README, the illustrated guides and Pages (including `docs/zh-CN.html`'s 表格问答) wait for phase 4.
- [ ] **Step 4: Run `npm test`.** Expected: PASS.
- [ ] **Step 5: Commit:** "Describe asking in the box in the guide, PRODUCT.md and the changelog".
