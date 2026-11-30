"""Read the deck and list what appears on each slide, in animation order.

Used by make_script.py so the script always follows the real slides.
Each slide -> list of "beats": one beat per animation group (title first).
"""
import re
from pathlib import Path

from pptx import Presentation

DECK = Path(__file__).resolve().parents[2] / "presentation" / "Presentation_SecureSign_N05_G05.pptx"
NAME = re.compile(r"a(\d+)_\d+_\w+")


def beats(deck=DECK):
    prs = Presentation(deck)
    out = []
    for slide in prs.slides:
        groups = {}
        title = next((" ".join(sh.text_frame.text.split()) for sh in slide.placeholders
                      if sh.has_text_frame and sh.text_frame.text.strip()), "")
        for shp in slide.shapes:
            m = NAME.fullmatch(shp.name or "")
            if not m or not shp.has_text_frame:
                continue
            txt = " ".join(shp.text_frame.text.split())
            if not txt:
                continue
            groups.setdefault(int(m.group(1)), [])
            if txt not in groups[int(m.group(1))]:
                groups[int(m.group(1))].append(txt)
        items = []
        for g in sorted(groups):                 # group 1 is the kicker; the slide title comes right after it
            line = " · ".join(t for t in groups[g] if t != title)
            if line:
                items.append(line)
            if g == 1 and title:
                items.append(title)
        out.append(items)
    return out


if __name__ == "__main__":
    for i, items in enumerate(beats(), 1):
        print(f"--- slide {i}")
        for k, t in enumerate(items, 1):
            print(f"  {k}. {t}")
