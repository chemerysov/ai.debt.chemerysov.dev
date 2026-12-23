# /// script
# requires-python = ">=3.12"
# dependencies = ["pymupdf"]
# ///
# The empty space at the foot of each page of the report's PDF, as a share of the page's text area: a figure or table
# too tall for what is left of a page moves whole to the next and leaves a gap. The last page of a section is marked.
#   uv run test/gaps.py [dist/files/ai-data-center-debt.pdf] [least share]
import sys

import pymupdf

path = sys.argv[1] if len(sys.argv) > 1 else "dist/files/ai-data-center-debt.pdf"
least = float(sys.argv[2]) if len(sys.argv) > 2 else 0.2
top, foot = 48, 842 - 54
pages = []
for page in pymupdf.open(path):
    ends = [b[3] for b in page.get_text("blocks") if b[3] < foot + 4 and b[4].strip()]
    # A rectangle nearly as tall as the page is its background, not a mark on it.
    ends += [d["rect"].y1 for d in page.get_drawings() if d["rect"].y1 < foot + 4 and 2 < d["rect"].width + d["rect"].height and d["rect"].height < 600]
    # The running foot names the section.
    name = "".join(b[4] for b in page.get_text("blocks") if b[1] > foot + 4).partition("\u00b7")[2].strip("0123456789 \u2002\n")
    pages.append(((foot - max(ends, default=top)) / (foot - top), name))
inside = []
for i, (gap, name) in enumerate(pages):
    last = i + 1 == len(pages) or pages[i + 1][1] != name
    if not last:
        inside.append(gap)
    if gap >= least:
        print(f"page {i + 1:>2}: {gap:.0%} empty{'  (end of a section)' if last else ''}")
print(f"{len(pages)} pages; inside a section {sum(g >= least for g in inside)} at least {least:.0%} empty, mean {sum(inside) / len(inside):.0%}")
