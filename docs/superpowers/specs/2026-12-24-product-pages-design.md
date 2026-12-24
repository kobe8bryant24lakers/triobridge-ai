# Product pages

Asked on 2026-12-24: "Optimize the product pages overall to make them look better and more premium." Read as the website: the homepage in English and Chinese.

## What was wrong

- The hero showed three drawn books, not the product. The only picture of the product was one small screenshot, 3,000 px down.
- What each app can do was three dense lists of text.
- Headings used whatever serif the computer had. On Windows, Chinese headings fell back to SimSun.
- Nothing on the page was TrioBridge's own except its icon.

## Acceptance

1. The first screen shows what the product does in Word, Excel and PowerPoint, with real results.
2. Both languages have the same structure, and each shows the interface in its own language.
3. Every feature, step, requirement and download that the page named before is still there.
4. No script, nothing loaded from another site, and it all works from 360 px up, by keyboard, without motion, and in print.
5. Text meets WCAG AA contrast.

## Approaches

- **Polish the page as it is.** New spacing and type around the same books and lists. Cheap, and it would still not show the product.
- **A dark, glowing page.** The usual look for AI products. It would say nothing about this one, and the app itself is light and calm.
- **Porcelain, with the mark as the building (chosen).** The app is already "refined porcelain": indigo on white. The page takes that further, and draws the icon's three arches as wide as the page.

## Design

- **The arcade.** Three arches, with the middle one tallest and the right one lowest, as in the icon. Each holds one app: a page behind the real rewrite card, a sheet on solid indigo behind the real formula card, a crowded slide behind its redesign. A double line, thick and thin like the rings on a porcelain bowl, runs around each arch and along the ground they stand on, across the whole page. It returns above the downloads and the footer, and nothing else is decoration.
- **Chapters.** Word, Excel, PowerPoint and asking get one each, with a different picture: a page and its pane, a sheet on an indigo band, a slide before and after with a deck below it, a conversation in an arch. The lists of abilities stay, one line each.
- **The guide** shows the window at full width and sharp enough for a large screen, with the four steps under it. **Downloads** are on a night-blue band, with one main button per system. The page's order is now features, guide, install, compatibility, and the menu follows it.
- **Type.** Source Serif 4 and Noto Serif SC, which are drawn to go together, for headings only. They are cut to the characters in use, 21 kB for both, and served from the site. Everything else stays in the system's own type.
- **Motion.** The arches draw themselves once and the cards rise into them. Nothing else moves by itself, and nothing moves at all when the system asks for less motion.
- **Narrower.** From 900 px down the arches become a strip to swipe, and the chapters one column.
- **Pictures** are the real interface over the guides' fictional workshop. The slides are drawn by the app's own renderer. Captions say that the text and data are fictional.

## Checks

`tests/pages.test.mjs`: both pages have one structure; each picture is in the page's language at the size it declares; the site publishes what its pages use and nothing else; the type can draw every heading. `tests/pages-e2e/hosted.spec.ts`, in Chromium and WebKit: the arches stand on one line from 1440 to 390 px, the strip can be swiped to its end, each arch leads to its chapter without a script, everything is in place after the motion, nothing comes from elsewhere.
