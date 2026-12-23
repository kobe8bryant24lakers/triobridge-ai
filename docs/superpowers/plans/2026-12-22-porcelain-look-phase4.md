# Refined porcelain, phase 4: one brand

> Executed inline by the author, test first, like phases 1–3. Spec: `docs/superpowers/specs/2026-12-22-porcelain-look-design.md`, "Phase 4: one brand".

**Goal:** the homepage, its icon and both illustrated guides look like the app and describe today's screens; the other documents use its names.

**Approach:** colours come from the app's light tokens. Pictures come from the running app in an Office pane over the guides' fictional workshop, with a model that answers from a script; model setup comes from the packaged page over the real shared store in a throwaway folder. Each deck is edited in place, shape by shape, so its links, page numbers and layout stay.

## Constraints

- The marks and drawings of Word, Excel and PowerPoint keep their colours. Text on every new colour stays at AA.
- 34 slides in English and 38 in Chinese; section names and links as they are.
- Fictional workshop data only; no demo notice, no key, no account detail in a picture, an alternative text, a note or a file property.
- `docs/TESTING.md`'s dated records don't change.
- Downloads stay on v0.17.4 until the release.

## Review focus

- A name in a guide that the app no longer shows, in either language.
- Text that no longer fits its box in the reader's PowerPoint, where Arial or Hiragino may be replaced.
- A picture stretched, or a control cut in half, when a new picture has another shape.
- An old green left in a hover, a focus ring, a selection or print.
- The homepage at 320px, where the longer sentences wrap.

## Tasks

- [ ] **1. Two flaws the new pictures show.** The fade over a card's buttons dims the card's last line: a WebKit and Chromium test measures the gap, then the fade gets no taller than the space above it. The box's example fits the result: `refineExample(kind)` for formula, table, document and outline.
- [ ] **2. The homepage.** Tests first: no teal in `docs/site.css`, the pages or their icon; `docs/assets/icon.svg` equals `public/icon.svg`; each page shows the workbench in its own language at the size it declares; retired names. Then the colours, the icon, both pictures and the text. Check at 320, 390, 768 and 1280px.
- [ ] **3. The guides' tests.** Every 「name」 in the Chinese deck, its README and `POWERPOINT.md` is a string of the app; names retired in phases 1–3 join `RETIRED`; the cover names the version the pictures are from; no teal in a slide. They fail on today's decks.
- [ ] **4. The guides.** New pictures, alternative text, text, notes, colours and file properties in both decks. A fit check measures every text box with the deck's fonts; every slide is rendered and looked at.
- [ ] **5. The other documents.** READMEs, `POWERPOINT.md`, `LOCAL-MODELS.md`, `PRODUCT.md` and the checklist in `TESTING.md`.
- [ ] **6. Gates:** `npm run format:check`, `npm run check`, the Playwright suite, `npm run test:pages`, the offline build. Then the pull request, based on `fix/mac-service-entries`.
