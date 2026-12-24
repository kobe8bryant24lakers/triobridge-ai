# New decks start in indigo

Decided on 2026-12-23, after v0.18.0: "Should new decks start in indigo instead of dark green?" "Yes." The app, its icon, the homepage and the guides turned indigo in v0.18.0. The slides it makes were the last of the old green.

## Today

- A deck nobody has styled gets `DEFAULT_THEME`: accent `#28604A`, ink `#25362D`, page `#FAFCF9`. So do a chart card's slide, and a redesign of a slide that has no color of its own.
- Several quiet colors are written down as greenish greys and used in every theme: the grid and axis of a chart, a table's lines, the footer. On a dark slide the table's lines are nearly white. On Blue briefing and Paper and ink the footer's grey misses 4.5:1, so it falls back to black.
- Of the six chart colors, the last two (sage and rose) are the same to a reader with red-green color blindness: 3.9 apart in OKLab, where 8 is the least that works. Five of the six are too grey to be told by hue.

## Acceptance

1. A new deck, a chart card's slide and **统一文字样式** start in the app's own indigo, `#2447A8`, with navy ink on a page a breath off white, in each look (经典, 醒目, 简约), both sizes and both languages.
2. No quiet color is green any more, in any theme. Lines and footers take the deck's own ink, so they suit a dark page and a warm one too.
3. The default deck's six chart colors can be told apart by readers with red-green color blindness, in the order they are used and around a pie, and each stands 3:1 off the page. The preview and the file use the same six.
4. All text on default slides keeps 4.5:1, on cards and on the cover's band too.
5. Decks that exist don't change. A look someone picked, a theme or a template keeps its accent, ink, page and chart colors.
6. Slides added to a deck made before this stay green like the rest of it: a slide made again, and a chart taken from a slide. A chart from a slide takes that slide's look in any deck, as a slide made again already does.
7. The guides show decks as the app now makes them.

## Approaches

- **The brand's indigo as the accent, and quiet colors mixed from the deck's ink (chosen).** One place says what a new deck looks like. The other themes lose their stray greens at the same time.
- **Only swap the accent.** Three values, but green-grey lines and an olive page would show under the indigo.
- **Make indigo a fourth quick theme and keep green as the default.** Nothing changes for anyone who doesn't look for it, which is not what was asked.

## Design

- `DEFAULT_THEME` moves to `design-themes.ts`, beside the other themes, so `chartPalette()` without a theme gives the same colors as a deck without one. `render.ts` still exports it.

  | | |
  | --- | --- |
  | accent | `#2447A8`, the app's `brand` token |
  | ink | `#18202F`, its `ink` token |
  | page | `#FAFBFE` |
  | chart colors | `#2447A8` indigo, `#3796C2` sky, `#BC7F22` ochre, `#A8475C` brick, `#739140` sage, `#B070B5` mauve |

  The hues are those of the old palette, stronger and further apart. A second series stays in the blue family, so the usual chart of two is calm. Next to each other, and where a pie closes, the closest two are 9.9 apart for red-green color blindness and 17.5 for everyone else, where 15 is the least that works.
- `chartLines` mixes the grid (11%) and the axis (20%) from the ink on a light page, as it already did on a dark one. Those shares give the old lines on the old page. A table's lines are its grid, and a scene's table carries the color, so the preview and the file can't differ. The footer takes the muted ink that supporting lines have.
- The look of a TrioBridge slide is read from its words, and a plain slide of an old deck has nothing green on it but its ink. `slideLook` therefore knows that ink, `#25362D`, and answers with the old accent and second color.
- `slideSource` gives a chart taken from slides their look, with PowerPoint's own theme colors where it tells them. The card draws the chart in it, on its page color. Like a slide made again, the new slide says the original's footer and no page number.

## Left out

- The other quick themes' chart colors 3 to 6, which keep the pair that is hard to tell apart. They belong to looks people have already picked.
- A whole new deck, or a chart of typed figures, added to a presentation in another color. Nothing on those slides is read, so they start in indigo. **使用当前演示稿** in the design panel, or the accent color, matches them.
