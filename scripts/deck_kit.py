"""Angela Slides deck kit: python-pptx helpers for a McIntire-style consulting deck.

Copied and generalised from Patrick's CarMax D3 builder (outputs/carmax-d3-deck-design/deck_v2.py, tracker.py).
The look (colours, font, sections, logo, tracker) comes from a brand.json file, so each group sets its own identity.

Usage:
    import deck_kit as K
    K.load_brand("path/to/brand.json")
    prs = K.new_deck()
    s = K.content_slide(prs, "Assertive SAS title that argues the point", n=5, section=1, notes="sources...")
    K.block(s, 0.5, K.TOP, 6, 2, ["**Bold lead-in.** Full sentence of evidence.^1^"])
    K.works_cited(prs, ["1  Source A ...", "2  Source B ..."], n=30)
    prs.save("deck.pptx"); K.check(prs)
"""
import json, os, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

# ---------------- brand (overwritten by load_brand) ----------------
BRAND = {}
FONT = "Avenir Next LT Pro"
PAL = dict(BG="FFFFFF", BAR="11319A", INK="0C1D57", ACC="11319A", HI="F3D347", SOFT="D8E3F0", PANEL="FDF6CF", WHITE="FFFFFF")
SECS = ["Introduction", "Proposal", "Marketing Plan", "Financial Analysis", "Appendix"]
LOGO = None
TITLE_PT, MIN, CHART_MIN, PAGE_PT, NAV_PT = 36, 20, 18, 18, 16
TRACKER = "stops"            # "stops" | "none"
W, H, M = 13.333, 7.5, 0.5
BAR_H = 1.3
TOP, BOTTOM = BAR_H + 0.25, 6.45   # content area; tracker sits below BOTTOM

def load_brand(path):
    """Read brand.json (see templates/brand.json) and set every module-level setting."""
    global BRAND, FONT, PAL, SECS, LOGO, TITLE_PT, MIN, CHART_MIN, PAGE_PT, NAV_PT, TRACKER, TOP, BOTTOM
    with open(path) as f: BRAND = json.load(f)
    FONT = BRAND.get("font", FONT)
    PAL = {**PAL, **{k: v.upper().lstrip("#") for k, v in BRAND.get("colors", {}).items()}}
    SECS = BRAND.get("sections", SECS)
    lg = BRAND.get("logo")
    LOGO = os.path.join(os.path.dirname(os.path.abspath(path)), lg) if lg else None
    sz = BRAND.get("sizes", {})
    TITLE_PT, MIN, CHART_MIN = sz.get("title", TITLE_PT), sz.get("body_min", MIN), sz.get("chart_min", CHART_MIN)
    PAGE_PT, NAV_PT = sz.get("page_number", PAGE_PT), sz.get("tracker", NAV_PT)
    TRACKER = BRAND.get("tracker", TRACKER)
    if TRACKER == "none": BOTTOM = 6.85
    return BRAND

# ---------------- text measurement ----------------
_FONTS = {}
def tw(t, pt, bold=False):
    """Approximate text width in inches (Avenir Next metrics if available, else 0.55 em per character)."""
    try:
        from PIL import ImageFont
        if bold not in _FONTS: _FONTS[bold] = ImageFont.truetype('/System/Library/Fonts/Avenir Next.ttc', 200, index=0 if bold else 7)
        return _FONTS[bold].getlength(t) / 200 * pt / 72
    except Exception:
        return len(t) * 0.55 * pt / 72
def rgb(h): return RGBColor.from_string(h)

# ---------------- primitives (all rounded) ----------------
def rbox(s, x, y, w, h, fill=None, line=None, lw=1.25, r=0.16, name="Rounded box"):
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.adjustments[0] = min(0.5, r / min(w, h))
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb = rgb(line); sh.line.width = Pt(lw)
    else: sh.line.fill.background()
    sh.shadow.inherit = False; sh.name = name
    return sh
def pill(s, x, y, w, h, fill, **k): return rbox(s, x, y, w, h, fill=fill, r=h / 2, **k)
def dot(s, cx, cy, d, fill, line=None, lw=1.5, name="Circle"):
    sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb = rgb(line); sh.line.width = Pt(lw)
    else: sh.line.fill.background()
    sh.shadow.inherit = False; sh.name = name; return sh
def rpic(s, path, x, y, w, h, r=0.2, crop=None, name="Rounded picture"):
    pic = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h)); pic.name = name
    if crop: pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom = crop
    geom = pic._element.spPr.find(qn("a:prstGeom")); geom.set("prst", "roundRect")
    av = geom.find(qn("a:avLst"))
    if av is None: av = etree.SubElement(geom, qn("a:avLst"))
    gd = etree.SubElement(av, qn("a:gd")); gd.set("name", "adj"); gd.set("fmla", f"val {int(min(50000, r / min(w, h) * 100000))}")
    return pic

def shadow(sh, blur_pt=5, alpha=40):
    """PowerPoint Outer > Offset: Center (blur 5 pt, size 102 %, black 40 %). Use only on outer objects: photos, cards, panels."""
    spPr = sh._element.spPr
    for old in spPr.findall(qn("a:effectLst")): spPr.remove(old)
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    o = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(int(blur_pt * 12700)), sx="102000", sy="102000", algn="ctr", rotWithShape="0")
    c = etree.SubElement(o, qn("a:prstClr"), val="black"); etree.SubElement(c, qn("a:alpha"), val=str(alpha * 1000))
    return sh

def text(target, content, x=None, y=None, w=None, h=None, size=None, color=None, bold=False, align="l", anchor="t",
         spacing=None, pad=(0, 0), name="Text", wrap=True):
    """content: str or list of paragraphs. Marks: **bold**  ##accent bold##  ^n^ endnote number (superscript).
    A paragraph may start with [size], e.g. "[28]**$1.2M**"."""
    size = size or MIN; color = color or PAL["INK"]
    if x is None: sh = target
    else:
        sh = target.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); sh.name = name
    tf = sh.text_frame; tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = Inches(pad[0]); tf.margin_top = tf.margin_bottom = Inches(pad[1])
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    for i, ptxt in enumerate(content if isinstance(content, list) else [content]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        if spacing: p.line_spacing = spacing
        sz = size; m = re.match(r"^\[(\d+(?:\.\d+)?)\]", ptxt)
        if m: sz = float(m.group(1)); ptxt = ptxt[m.end():]
        for tok in re.split(r"(\*\*.+?\*\*|##.+?##|\^\d+(?:[,–-]\d+)*\^)", ptxt):
            if not tok: continue
            r = p.add_run(); f = r.font; f.name = FONT; f.size = Pt(sz); f.bold = bold; f.color.rgb = rgb(color)
            if tok.startswith("**"): r.text = tok[2:-2]; f.bold = True
            elif tok.startswith("##"): r.text = tok[2:-2]; f.bold = True; f.color.rgb = rgb(PAL["ACC"])
            elif tok.startswith("^"):
                r.text = tok[1:-1]; f.color.rgb = rgb(PAL["ACC"]); f.bold = True
                r._r.get_or_add_rPr().set("baseline", "30000")
            else: r.text = tok
    return sh

# ---------------- page furniture ----------------
def page_number(s, n):
    """Bottom right, bold. Uses a live slide-number field so it follows the slide order; n is the fallback text."""
    tb = text(s, str(n), W - M - 0.7, 6.98, 0.7, 0.4, size=PAGE_PT, color=PAL["INK"], bold=True, align="r", anchor="m", name="Page number")
    r = tb.text_frame.paragraphs[0].runs[0]._r
    fld = etree.Element(qn("a:fld"), id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", type="slidenum")
    fld.append(r.find(qn("a:rPr"))); t = etree.SubElement(fld, qn("a:t")); t.text = str(n)
    r.addprevious(fld); r.getparent().remove(r)
    return tb

def tracker(s, active):
    """Discreet section tracker: stops on a line. Done = filled with a check, current = highlight dot + bold label."""
    if TRACKER == "none" or active is None: return
    y, x0, x1 = 6.92, 1.0, 11.3
    step = (x1 - x0) / max(1, len(SECS) - 1)
    a = x0 + active * step
    pill(s, x0, y - 0.025, x1 - x0, 0.05, fill=PAL["SOFT"], name="Tracker line")
    if active: pill(s, x0, y - 0.04, a - x0, 0.08, fill=PAL["ACC"], name="Tracker done")
    for i, sec in enumerate(SECS):
        c = x0 + i * step; done, on = i < active, i == active
        if done:
            d = dot(s, c, y, 0.3, PAL["ACC"], name="Stop done")
            text(d, "✓", size=NAV_PT - 4, color=PAL["WHITE"], bold=True, align="c", anchor="m"); d.text_frame.word_wrap = False
        elif on: dot(s, c, y, 0.34, PAL["HI"], line=PAL["ACC"], lw=2, name="Stop current")
        else: dot(s, c, y, 0.24, PAL["WHITE"], line=PAL["SOFT"], lw=2.25, name="Stop ahead")
        w = tw(sec, NAV_PT, on) + 0.2
        text(s, f"**{sec}**" if on else sec, c - w / 2, y + 0.17, w, 0.3, size=NAV_PT,
             color=PAL["INK"] if on else PAL["ACC"], align="c", anchor="m", name="Nav label", wrap=False)

def content_slide(prs, title, n, section=None, notes=""):
    """Background, full-width SAS bar with the bold title, optional logo top right, tracker, page number, speaker notes."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(PAL["BG"])
    rbox(s, -0.4, -0.6, W + 0.8, BAR_H + 0.6, fill=PAL["BAR"], r=0.3, name="SAS bar")   # rounded corners sit off the slide
    title_w = W - 2 * M
    if LOGO:
        from PIL import Image
        iw, ih = Image.open(LOGO).size; lh = 0.7; lw = lh * iw / ih
        tile_w, tile_h = lw + 0.3, lh + 0.2
        pill(s, W - M - tile_w, (BAR_H - tile_h) / 2, tile_w, tile_h, fill=PAL["WHITE"], name="Logo tile")
        s.shapes.add_picture(LOGO, Inches(W - M - tile_w + 0.15), Inches((BAR_H - lh) / 2), Inches(lw), Inches(lh)).name = "Logo"
        title_w -= tile_w + 0.3
    text(s, f"**{title}**", M, 0.08, title_w, BAR_H - 0.16, size=TITLE_PT, color=PAL["WHITE"], anchor="m", spacing=0.85, name="SAS title")
    tracker(s, section); page_number(s, n)
    s.notes_slide.notes_text_frame.text = notes
    return s

def block(s, x, y, w, h, body, fill=None, pad=0.25, size=None, color=None, anchor="t", r=0.22, shade=True, name="Text block"):
    """One rounded panel holding full-sentence paragraphs with bold lead-ins (the house text style)."""
    b = rbox(s, x, y, w, h, fill=fill or PAL["PANEL"], r=r, name=name)
    text(b, body, size=size, color=color, anchor=anchor, pad=(pad, pad * 0.7), spacing=0.95)
    if shade: shadow(b)
    return b

def big_num(s, x, y, w, num, cap, nsize=44, color=None):
    text(s, f"**{num}**", x, y, w, nsize / 72 * 1.1, size=nsize, color=color or PAL["ACC"], anchor="b", spacing=0.85)
    text(s, cap, x, y + nsize / 72 * 1.12, w, 0.9, spacing=0.95)

def works_cited(prs, entries, n, title="Works Cited", per_slide=9):
    """Works Cited goes at the very END, after the appendix. Entries are numbered endnotes grouped by slide,
    e.g. ["Slide 3", "1  Source ...", "2  Source ...", "Slide 4", "3  ..."]. Splits over several slides if needed."""
    out = []
    for k in range(0, len(entries), per_slide):
        s = content_slide(prs, title if k == 0 else f"{title} (continued)", n + len(out), section=None)
        body = [f"**{e}**" if e.lower().startswith("slide ") else e for e in entries[k:k + per_slide]]
        text(s, body, M, TOP, W - 2 * M, BOTTOM - TOP, size=MIN, spacing=0.95, name="Works cited")
        out.append(s)
    return out

def new_deck():
    prs = Presentation(); prs.slide_width = Inches(W); prs.slide_height = Inches(H); return prs

def check(prs):
    """Rule check: fonts under the floor, wrong typeface, square shapes/pictures. Prints problems; returns True if clean."""
    bad = []
    small_ok = {"Nav label": NAV_PT, "Page number": PAGE_PT}
    skip = {"Stop done"}   # check-mark glyph inside a tracker dot is a graphic, not text
    for n, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            if sh.shape_type == 13:
                g = sh._element.spPr.find(qn("a:prstGeom"))
                if sh.name != "Logo" and (g is None or g.get("prst") != "roundRect"): bad.append((n, sh.name, "picture not rounded"))
            elif sh.shape_type == 1 and sh.auto_shape_type not in (MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.OVAL):
                bad.append((n, sh.name, f"shape {sh.auto_shape_type}"))
            if sh.has_text_frame and sh.name not in skip:
                lim = small_ok.get(sh.name, CHART_MIN if sh.name.startswith("Chart") else MIN)
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip(): continue
                        if r.font.size and r.font.size.pt < lim: bad.append((n, sh.name, f"{r.font.size.pt:g} pt: {r.text[:30]!r}"))
                        if r.font.name and r.font.name != FONT: bad.append((n, sh.name, f"font {r.font.name}"))
            if sh.name == "SAS title":
                sizes = {r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size}
                if min(sizes, default=TITLE_PT) < 32: bad.append((n, sh.name, f"SAS title {sizes} pt, needs >= 32"))
    print("rule check:", "clean" if not bad else "")
    for b in bad: print("  slide %d  %s  %s" % b)
    return not bad
