"""Rule check on any finished .pptx (built or ported): font, sizes, square corners, SAS title size.
Usage: python3 audit.py deck.pptx brand.json
Copied from Patrick's CarMax D3 audit.py; font and limits now come from brand.json."""
import sys, json
from pptx import Presentation
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
deck, brand = sys.argv[1], json.load(open(sys.argv[2]))
FONT = brand.get("font", "Avenir Next LT Pro"); sz = brand.get("sizes", {})
MIN = sz.get("body_min", 20); EXEMPT = {"Nav label", "Page number", "Logo", "Stop done"}
for i, s in enumerate(Presentation(deck).slides, 1):
    out = []
    for sh in s.shapes:
        el = sh._element
        g = el.find(f".//{A}prstGeom"); prst = g.get("prst") if g is not None else None
        txt = sh.has_text_frame and sh.text_frame.text.strip()
        filled = el.find(f".//{{http://schemas.openxmlformats.org/presentationml/2006/main}}spPr/{A}solidFill") is not None
        if prst == "rect" and (sh.shape_type == 13 or filled) and sh.name not in EXEMPT and not sh.name.startswith("Graphic"):
            out.append(f"square corners: {sh.name}")
        for r in el.iter(f"{A}rPr"):
            f = r.find(f"{A}latin"); size = int(r.get("sz", 0)) / 100
            if f is None or f.get("typeface") != FONT: out.append(f"font {f.get('typeface') if f is not None else None}: {sh.name}")
            if size and size < MIN and sh.name not in EXEMPT and not sh.name.startswith("Chart"): out.append(f"{size:g} pt: {sh.name} {txt[:30]!r}")
        if sh.name == "SAS title":
            szs = {int(r.get('sz', 0)) / 100 for r in el.iter(f'{A}rPr')}
            if min(szs, default=36) < 32: out.append(f"SAS title {szs} pt (needs >= 32)")
    print(f"slide {i}:", "; ".join(sorted(set(out))) or "ok")
