"""Cuts the website's display type to the characters its headings use, about 25 kB in all.

Run it after changing a heading on docs/zh-CN.html; tests/pages.test.mjs says when that is needed.
The Latin half covers all of ASCII and needs no new cut for English headings.

  pip install fonttools brotli
  python scripts/cut-display-type.py <SourceSerif4[opsz,wght].ttf> <NotoSerifSC[wght].ttf>

Both fonts are under the SIL Open Font License, from https://github.com/google/fonts, in
ofl/sourceserif4 and ofl/notoserifsc. "Source" is a reserved name, so the cuts carry our own.
"""

import html
import pathlib
import re
import sys

from fontTools import subset
from fontTools.ttLib import TTFont
from fontTools.varLib import instancer

DOCS = pathlib.Path(__file__).resolve().parent.parent / "docs"
FAMILY = "TrioBridge Display"
# ASCII, then no-break space, middle dot, times, dashes, quotes, ellipsis and arrow.
LATIN = {*range(0x20, 0x7F), 0xA0, 0xB7, 0xD7, 0x2013, 0x2014, 0x2018, 0x2019, 0x201C, 0x201D, 0x2026, 0x2192}
KEPT_NAMES = (0, 1, 2, 3, 4, 5, 6, 13, 14)  # with the copyright and the licence


def headings(page):
    text = (DOCS / page).read_text(encoding="utf-8")
    parts = [m[1] for m in re.findall(r"<(h[1-3])\b[^>]*>(.*?)</\1>", text, re.S)]
    parts += [m[1] for m in re.findall(r'<(\w+) class="display">(.*?)</\1>', text, re.S)]
    return {ord(c) for part in parts for c in html.unescape(re.sub(r"<[^>]+>", "", part))}


def cut(font, axes, characters, name):
    missing = characters - set(font.getBestCmap())
    if missing:
        sys.exit(f"{name}: the font has no {', '.join(map(chr, sorted(missing)))}")
    font = instancer.instantiateVariableFont(font, axes)
    options = subset.Options()
    options.layout_features = ["kern", "liga", "ccmp", "locl", "mark", "mkmk", "halt", "chws"]
    options.name_IDs = list(KEPT_NAMES)
    options.hinting = False
    options.drop_tables += ["STAT"]  # only for a font with axes
    cutter = subset.Subsetter(options)
    cutter.populate(unicodes=characters)
    cutter.subset(font)
    for name_id, value in ((1, FAMILY), (2, "Regular"), (3, name), (4, FAMILY), (6, "TrioBridgeDisplay-Regular")):
        font["name"].removeNames(nameID=name_id)
        font["name"].setName(value, name_id, 3, 1, 0x409)
    font.flavor = "woff2"
    target = DOCS / "assets/fonts" / f"{name}.woff2"
    target.parent.mkdir(parents=True, exist_ok=True)
    font.save(target)
    print(f"{target.relative_to(DOCS)}: {len(characters)} characters, {target.stat().st_size} bytes")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    cut(TTFont(sys.argv[1]), {"opsz": 60, "wght": 400}, LATIN, "display-latin")
    han = {c for page in ("index.html", "zh-CN.html") for c in headings(page) if c >= 0x2E80}
    cut(TTFont(sys.argv[2]), {"wght": 440}, han, "display-han")
