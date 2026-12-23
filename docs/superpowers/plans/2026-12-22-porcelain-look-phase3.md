# Refined porcelain, phase 3 (states and setup): Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A card says what it is doing, what it wrote, or what went wrong with the button that fixes it; and setting up a model starts from a list of services.

**Architecture:** A service is recognised by its address (`serviceOf`), and both editions' settings share one `ConnectionForm` around a `ServiceList`. The card's states are three small parts, `FailureNote`, `Waiting` and the footer's written line, used by `ResultPanel`, `PptCard` and Word's outline through `ActionFooter`. Runs keep the error they caught, not its text, so its cause survives to the card and follows the interface language. `App` carries a card to its model's settings and back.

**Tech Stack:** React 19, TypeScript, plain CSS custom properties, Fluent System Icons (headless), Vitest + Testing Library, `node --test`, Playwright (Chromium and WebKit).

**Spec:** [2026-12-22-porcelain-look-design.md](../specs/2026-12-22-porcelain-look-design.md), section "Phase 3: states and setup".

## Global Constraints

- Everything in the phase 1 plan's Global Constraints.
- What the model is asked and what is written to Office don't change, with two exceptions the spec names: the guidance behind questions about the add-in follows the new settings page, and a page's direct requests to `https://api.anthropic.com` carry `anthropic-dangerous-direct-browser-access: true`.
- A key never follows a change of address or format, is never read back in the shared edition, and is never exported or logged.
- Saved models are not migrated: what v0.17.4 stored opens and saves back unchanged.
- More tools (`variant="page"`) keeps its own progress line, messages and confirmations.
- Error texts from `model-client.ts` and the local service stay as they are, so `model-ui-messages.ts` keeps translating them.
- Guides, READMEs, TESTING.md and LOCAL-MODELS.md follow in phase 4. The in-app guide and guidance follow here.

## Review Focus

1. **A model saved by v0.17.4 in any shape** (another model on a known service, a trailing slash or a full endpoint as its address, Claude at `/v1`, a local one with a key, `/model-proxy/…`): opens on the right service, and saving it untouched stores the same profile. → Task 2.
2. **The interface language changes while a card waits, is stuck or is written**: every word follows. → Tasks 3, 4 and 5.
3. **The model is changed, switched or deleted while a card is stuck**: the card stops blaming the old settings, and 重试 asks the model in use now. → Task 3.
4. **Long names at 320px**: a 100-character model name, a 31-character sheet name, a PowerPoint step in English. → Tasks 4 and 5.
5. **The button just pressed goes away** when a wait takes its place: the keyboard stays in the card. → Task 4.

---

### Task 1: Know a service by its address, and start new models on current ones

**Files:**
- Modify: `src/core/model-presets.ts`, `src/core/profile-store.ts`, `scripts/model-protocol.mjs`
- Test: create `tests/model-presets.test.ts`; update `tests/core.test.ts`, `tests/model-protocol-local.test.mjs`

**Interfaces:**
- `MODEL_PRESETS: readonly ModelPreset[]`, in the list's order: deepseek, qwen, openai, claude, openrouter. `interface ModelPreset { id; name; host; baseUrl; apiFormat; model; docsUrl; keyUrl }`.
- `LOCAL_SERVERS: readonly { name: string; baseUrl: string }[]`: Ollama `http://127.0.0.1:11434/v1`, LM Studio `http://127.0.0.1:1234/v1`.
- `serviceOf(profile: ProfileDetails): string`: a preset's id when both resolve to the same endpoint in the same format, else `'local'` for a loopback address, else `'custom'`; `''` for a profile with neither name nor model. Replaces `presetFor`.
- `serviceDefaults(service: string): Pick<ProfileDetails, 'name' | 'baseUrl' | 'apiFormat' | 'model'>`: a preset's own; local starts at Ollama's address, custom blank, both with no name or model.
- `automaticName(profile: ProfileDetails): string`: a local server's name, else 本机模型, else the address's host; `''` when the address isn't one.
- `customFormatSuffix` keeps its words, for `'local'` and `'custom'`.
- `emptyProfile().timeoutSeconds` is 180.
- `sendModelRequest` adds `anthropic-dangerous-direct-browser-access: 'true'` when the endpoint's origin is `https://api.anthropic.com` and `window` exists.

- [ ] **Step 1: Write the failing tests.** `tests/model-presets.test.ts`: 'recognises a service by its address, whatever its model' (each preset with another model; DeepSeek with a trailing slash; OpenAI by its full `/chat/completions` address; Claude at `https://api.anthropic.com/v1`); 'an address in another format is not the service' (`https://api.openai.com/v1` with `anthropic` is custom); 'a loopback address is a local model' (127.0.0.1, localhost, `[::1]`, either format); 'anything else is custom, and a blank profile is none' (`https://example.test/v1`, `/model-proxy/v1`, an address being typed); 'a new model starts from its service'; 'names a model from its address' (Ollama, LM Studio, 本机模型, `example.test`, blank); 'every preset resolves to one https endpoint and names where its key is made'. In `core.test.ts`: 'Anthropic gets its browser header from a page, and nobody else does' (a direct call to `https://api.anthropic.com` sends it on the model lookup and on the message; a Claude-format call to another host doesn't). In `model-protocol-local.test.mjs`: 'sends no browser header from Node'.
- [ ] **Step 2: Run** `npx vitest run tests/model-presets.test.ts tests/core.test.ts` and `node --test tests/model-protocol-local.test.mjs`. Expected: FAIL (no `serviceOf`; the header is missing).
- [ ] **Step 3: Implement**, with a comment on each preset table saying what was checked and when.
- [ ] **Step 4: Run** `npx vitest run` and `node --test tests/*.test.mjs`. Expected: PASS, after `tests/model-settings.test.tsx` and `ModelSettings.tsx` use `serviceOf` and the preset's own model.
- [ ] **Step 5: Commit** "Know a model service by its address, and start new models on current ones".

### Task 2: Set up a model from a list of services

**Files:**
- Create: `src/components/settings/{ServiceList,ApiKeyField,ConnectionForm}.tsx`, `src/components/settings/settings.css`
- Modify: `src/components/ModelSettings.tsx`, `src/App.tsx`, `src/components/assistant/Assistant.tsx`, `src/styles.css`, `src/components/GuidePage.tsx`, `src/core/conversation.ts`, `offline/verify-ui.mjs`
- Test: create `tests/model-setup.test.tsx`, `tests/e2e/model-setup.spec.ts`; update `tests/{model-settings,shared-settings,settings-sections,app,installer-ui-check,conversation}.test.*`, `tests/helpers/shell.ts`, `tests/e2e/{shell-helpers,pages-layout,workflows}.spec.ts`

**Interfaces:**
- `ServiceList({ value, saved, disabled, onChange, children })`: a radiogroup named 模型服务 / *Model service*, one 44px row each, `children` under the chosen one. With `saved` (the saved model's service) it shows that row alone, with 换一家 / *Change*, until asked.
- `ApiKeyField({ id, label, hint, value, placeholder, onChange, inputRef })`: the field with 显示密钥 / 隐藏密钥 as an icon inside it. It hides the key again whenever `value` is cleared from outside.
- `ConnectionForm` takes `{ draft, service, saved, disabled, testing, connectLabel, advanced, status, keyField, options, onService, onField, onAdvanced, onConnect, onSave, onCancel }` and holds the address, the model ID, 高级设置 and the buttons for both editions.
- `ModelSettings` gains `fix?: SettingsFix` and `onConnected?: () => void`; `type SettingsFix = 'key' | 'settings'` lives in `ConnectionForm.tsx`.
- `AssistantProps.onSettings: (fix?: SettingsFix) => void`, and `returned?: number`, which counts returns from a connection made for it: the focus goes to 重试 on a stuck card, else to the box.
- Test helpers: `chooseService(user, name)` and, for Playwright, `chooseService(page, name)`.

- [ ] **Step 1: Write the failing unit tests** `tests/model-setup.test.tsx`:
  - 'asks which service before anything else' (heading 你用哪家的模型？; seven radios in order, none checked, no button to connect; each row's address is its description).
  - 'opens the chosen service under its row' (key field named API Key with 粘贴 DeepSeek 的 API Key, the key page's link, the model the test uses, 连接并开始).
  - 'the first model goes straight to the workspace' (App: DeepSeek, key, 连接并开始: the work page is back, the box has the focus, the model menu names DeepSeek).
  - 'a warning keeps the page open'; 'a later model stays on the page, saved' (连接并保存).
  - 'a saved model shows its own service, and 换一家 the rest'; 'going back to its service brings its settings back, key included'; '其他兼容服务 starts from the saved address, and changing it drops the key'.
  - 'a local model needs an address and a model ID only' (Ollama pressed; LM Studio fills its own; saved under the name Ollama or LM Studio with no key).
  - 'offers the recommended model where another is set'.
  - 'puts the caret back in a refused key' (401), and in the first field that is missing.
  - 'opens nothing in the native window' (no links there, the key page's address as text).
  - `it.each` over v0.17.4 shapes, in both editions: 'opens %s on its service and saves it back unchanged'.
  - Shared: 'a new model has no 密钥操作: an empty key means none for a local one, and is asked for elsewhere'; 'a saved one keeps, replaces or removes its key'.
- [ ] **Step 2: Write the failing e2e tests** `tests/e2e/model-setup.spec.ts`: at 320 and 360px in both languages, every row is 44px, nothing is cut or scrolls sideways with each service open, and the note that doesn't fit leaves whole; a mouse click on a row puts the caret in its first field while the arrow keys stay on the radios; AA in both themes; the first model from the browser demo to an answer.
- [ ] **Step 3: Run** both. Expected: FAIL.
- [ ] **Step 4: Implement.** The panel stays mounted when the list folds to one row, so the focus stays. A blocked field gets the focus by name. `App` opens Settings with `fix`, skips its own heading focus for `'key'`, and returns on `onConnected`.
- [ ] **Step 5: Update** the tests that used the menu, through `chooseService`; the in-app guide and both languages of the guidance; `offline/verify-ui.mjs` (choose 本机模型; name, format and key in the new places; the first model returns to the workspace, so it reopens Settings for the language check).
- [ ] **Step 6: Run** `npx vitest run`, `npx playwright test model-setup pages-layout workflows shell-layout --trace off`, `npx vite build --config offline/vite.config.mjs`. Expected: PASS.
- [ ] **Step 7: Commit** "Set up a model from a list of services".

### Task 3: Say what went wrong, with the button that fixes it

**Files:**
- Create: `src/components/workbench/failure.ts`, `src/components/workbench/FailureNote.tsx`
- Modify: `src/core/model-client.ts`, `src/components/workbench/{ActionFooter,ResultPanel}.tsx`, `workbench.css`, `src/components/ReportPlan.tsx`, `src/components/assistant/{Assistant,ResultCard}.tsx`, `src/components/assistant/powerpoint/{PptCard.tsx,runtime.ts}`, `src/components/presentation/card-frame.tsx`, `src/components/{DeckGenerator,PresentationEdit}.tsx`
- Test: create `tests/failure.test.tsx`, `tests/e2e/card-states.spec.ts`; update tests that read a failed card

**Interfaces:**
- `ModelError` gains `status?: number`, set only from the model service's own answer (in the shared edition, when the error's code is `upstream`).
- `interface RunFailure { error: unknown; stopped: boolean; model?: RuntimeModelProfile }`. Text runs keep it in `generationError.failure`; `CardRunState.error` is `{ failure: RunFailure; retry?: () => void }`.
- `describeFailure(error: unknown): { title?: string; detail: string; fix?: SettingsFix; retryLeads: boolean }`, per the spec's table.
- `modelChanged(before?: RuntimeModelProfile, now?: RuntimeModelProfile): boolean`: another id, address, format, model, key, timeout or revision.
- `FailureNote({ failure, model, onRetry, retryDisabled, onSettings, retryRef, inFooter })`.
- `ActionFooterProps.failure?: ReactNode`, above the notice. `ResultPanel`, `ResultCard` and `PptCard` take `failure?: Omit<FailureNoteProps, 'inFooter'>`: alone when the card has nothing else, in the footer when it has. `CardParts.empty?: boolean` says a PowerPoint card has nothing to show.
- `ReportPlan` takes `footer?: Pick<ActionFooterProps, 'failure' | 'waiting' | 'onDiscard' | 'discardDisabled'>`; with it, 按提纲生成报告 (*Build report*) and 重新列提纲 end the card in the pinned footer. Folded under a report it keeps its row of buttons.
- `checkModel` throws `ModelError(…, 'config')`.

- [ ] **Step 1: Write the failing unit tests** `tests/failure.test.tsx`: `it.each` over the spec's table: title, second line and buttons in order, the first one solid, in both languages; 'a local service's own refusal does not blame the key' (shared 401 `local_auth`); 'on a result, its buttons are outlined and the write still works'; '更新密钥 opens Settings for the key'; 'after the model changes the card says so and 重试 leads, with the same request' (App, 401 then a new key, 连接并返回: 重试 has the focus; the second request equals the first); 'a stopped request is one quiet line'; 'a failed plan, slide change, chart and outline each show theirs'; 'the words follow the interface language'; 'the outline ends in the card's footer'.
- [ ] **Step 2: Write the failing e2e tests** in `card-states.spec.ts`: 'a stuck card fits and passes AA' (320 and 360px, both languages and themes, 401 alone and on a result); 'the outline's build button stays in the window'.
- [ ] **Step 3: Run** both. Expected: FAIL.
- [ ] **Step 4: Implement**, then update the tests that read 重试 or an alert in a card.
- [ ] **Step 5: Run** `npx vitest run` and `npx playwright test card-states card-footer result-card workflows complex-workflows presentation-workflows deck-generation-timeout --trace off`. Expected: PASS.
- [ ] **Step 6: Commit** "Say what went wrong, with the button that fixes it".

### Task 4: Show a wait as something happening

**Files:**
- Create: `src/components/workbench/Waiting.tsx`
- Modify: `src/ui/Mark.tsx`, `src/components/workbench/{ActionFooter,ResultPanel}.tsx`, `workbench.css`, `src/components/ReportPlan.tsx`, `src/components/assistant/{Assistant,Composer,ResultCard}.tsx`, `result-meta.ts`, `src/components/assistant/powerpoint/PptCard.tsx`
- Test: create `tests/waiting.test.tsx`; extend `card-states.spec.ts`; update tests that read 正在生成…

**Interfaces:**
- `interface WaitingInfo { label: string; model?: string }`; `Waiting({ label, model, lines })`: a `role="status"` line; seconds are `aria-hidden`; `lines` adds the four grey ones; after 20 seconds, the longer line.
- `waitingLabel(task: TaskSpec, stage: 'result' | 'refine' | 'outline'): string` in `result-meta.ts`.
- `ActionFooterProps.waiting?: WaitingInfo`: 250ms later it takes the place of the buttons and notes. If the focus was on one of them, the footer takes it.
- `Mark` gains `drawing?: boolean`.
- `ResultPanel`, `ResultCard` and `PptCard` take `waiting?: WaitingInfo` in place of `generating?: string`.
- `Composer`'s placeholder is the caller's: 可以先输入下一条要求 / *You can type the next request* while generating.

- [ ] **Step 1: Write the failing unit tests** `tests/waiting.test.tsx`, with fake timers: 'names what is happening for every task' (`it.each`, both languages, no two actions of one app sharing a vague 正在生成); 'counts the seconds, for the eye only' (6 秒, 1 分 5 秒; the status's text has none); 'says a model may be thinking after 20 seconds'; 'a card with nothing yet is the wait alone' (no heading, no buttons); 'a card with a result keeps it, and waits in its footer after a moment' (buttons at 200ms, the wait at 250ms, the buttons again when it ends); 'a quick step never flashes'; 'keeps the keyboard in the card when the pressed button goes'; 'a PowerPoint step reads as one' (正在规划页面; Planning slides); 'the box says you can type ahead'.
- [ ] **Step 2: Write the failing e2e tests** in `card-states.spec.ts`: 'a wait is in view after a long conversation'; 'it moves, and is still under reduced motion' (`getAnimations`); 'a long model name gives way, not the seconds' at 320px in both languages.
- [ ] **Step 3: Run** both. Expected: FAIL.
- [ ] **Step 4: Implement.** The mark is drawn with `pathLength="1"` and `stroke-dashoffset` over a pale copy of itself; its resting style is the whole mark.
- [ ] **Step 5: Run** `npx vitest run` and `npx playwright test card-states card-footer deck-generation-timeout presentation-workflows slide-plan --trace off`. Expected: PASS.
- [ ] **Step 6: Commit** "Show a wait as something happening".

### Task 5: After a write, say what happened and how to undo it

**Files:**
- Modify: `src/components/workbench/{ActionFooter,ResultPanel}.tsx`, `workbench.css`, `src/components/assistant/{Assistant,ResultCard}.tsx`, `result-meta.ts`, `src/components/assistant/powerpoint/PptCard.tsx`, `src/components/presentation/InsertBar.tsx`, `src/components/{DeckGenerator,PresentationEdit,DataChart}.tsx`
- Test: create `tests/written.test.tsx`; extend `card-states.spec.ts`; update every test that reads 已写入 in a card or a disabled write button

**Interfaces:**
- `interface Written { text: string; undo: string }`. `ActionFooterProps.written?: Written` and `InsertBarProps.written?: Written` take the place of the main action, `secondary`'s neighbour stays, 放弃 goes, and `alternatives` move behind ⋯ named by `menuLabel`.
- `writtenNote(write: { kind: WriteKind; run: Run; table?: TableContent; slides?: SlideContent[]; done?: string; demo: boolean }): Written` in `result-meta.ts`.
- `Assistant` keeps `written?: { kind: WriteKind; done?: string }` in place of the boolean; the runs' `outcome` stays.
- A card's `count` shows in every state; `status` is left for 待修正.
- Cards don't `notify` what the footer already says; pages still do.

- [ ] **Step 1: Write the failing unit tests** `tests/written.test.tsx`: `it.each` over the spec's table in both languages (replace, insert, report, sheet with its name, formula with the range Excel filled, outline, deck at the end and after a slide, slide changes, chart, the demo); 'nothing on a written card is disabled, and nothing says 放弃'; '⋯ keeps what still works'; 'a warning stays above it'; 'editing or refining it brings the write back'; 'a chart changed after its insertion can be inserted again'; 'the header keeps the size'; 'the focus stays in the card'; 'the finished run still says 已写入'; 'the box asks for the next thing, per app'.
- [ ] **Step 2: Write the failing e2e test** in `card-states.spec.ts`: 'a written card fits' at 320px in both languages, with a 31-character sheet name, and AA in both themes.
- [ ] **Step 3: Run** both. Expected: FAIL.
- [ ] **Step 4: Implement**, then update the tests that read the chip or the disabled button to the words of their own write.
- [ ] **Step 5: Run** `npx vitest run` and `npx playwright test card-states card-footer result-card workflows complex-workflows presentation-workflows pages-layout shell-layout --trace off`. Expected: PASS.
- [ ] **Step 6: Commit** "After a write, say what happened and how to undo it".

### Task 6: Describe it, and check the whole

**Files:**
- Modify: `DESIGN.md`, `CHANGELOG.md`, and whatever the review finds

- [ ] **Step 1:** DESIGN.md: model setup (the list, the saved model's row, the first run), the card's four states, `ActionFooter`'s order; remove what they replace. CHANGELOG Unreleased, in both languages, with the two retired default models and their dates.
- [ ] **Step 2:** `npm run format:check`, `npm run check`, `npx playwright test --trace off`, `npm run test:pages`, `npx vite build --config offline/vite.config.mjs`. Expected: PASS, with no skipped test that ran before.
- [ ] **Step 3:** Look at every new state and the settings page in both languages and themes, at 320, 360 and 1280px, in Chromium and WebKit, and sweep 300–1280px for overflow.
- [ ] **Step 4:** Self-review the whole branch against the spec's acceptance list and this plan's Review Focus. Fix what is found, each with a test that failed first.
- [ ] **Step 5: Commit** "Describe the card's states and model setup, and tidy what the last checks found".
