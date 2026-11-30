"""Move slide CONTENT from a group's deck into a clean deck, without the old deck's master/layout.
Copied from Patrick's CarMax D3 workflow (outputs/carmax-d3-deck-test-20261118/port.py); the font is now a parameter.
Every shape is copied as-is; only what depends on the old template is made explicit so it looks the same in the new file:
theme colours -> exact hex from the old theme, theme fonts -> the brand font, inherited font size/colour -> written on each run."""
import copy, io
from lxml import etree
from pptx.opc.package import Part
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
FONT = "Avenir Next LT Pro"

def theme_colors(src_slide):
    master = src_slide.slide_layout.slide_master
    theme = etree.fromstring(master.part.part_related_by(RT.THEME).blob)
    cs = theme.find(f".//{{{A}}}clrScheme"); out = {}
    for el in cs:
        k = etree.QName(el).localname; c = el[0]
        out[k] = c.get("val") if etree.QName(c).localname == "srgbClr" else c.get("lastClr")
    cmap = master._element.find(qn("p:clrMap")).attrib
    for alias, target in cmap.items(): out[alias] = out[target]
    out["phClr"] = None
    return out

def _resolve_scheme(root, colors):
    for sc in list(root.iter(f"{{{A}}}schemeClr")):
        v = colors.get(sc.get("val"))
        if not v: continue
        new = etree.Element(f"{{{A}}}srgbClr", val=v)
        for ch in sc: new.append(ch)
        sc.getparent().replace(sc, new)

def _lvl_defrpr(txBody, lvl):
    ls = txBody.find(f"{{{A}}}lstStyle")
    if ls is None: return None
    p = ls.find(f"{{{A}}}lvl{lvl + 1}pPr")
    return None if p is None else p.find(f"{{{A}}}defRPr")

def _bake_text(sp, default_color):
    """Write size, colour and font on every run so nothing depends on the old master (default 18 pt, tx1)."""
    style_color = None
    fr = sp.find(f".//{{http://schemas.openxmlformats.org/presentationml/2006/main}}style/{{{A}}}fontRef")
    if fr is not None and len(fr): style_color = copy.deepcopy(fr[0])
    for txBody in sp.iter(qn("p:txBody")):
        for p in txBody.iter(f"{{{A}}}p"):
            ppr = p.find(f"{{{A}}}pPr"); lvl = int(ppr.get("lvl", 0)) if ppr is not None else 0
            d = _lvl_defrpr(txBody, lvl)
            for r in list(p.iter(f"{{{A}}}r")) + list(p.iter(f"{{{A}}}fld")) + list(p.iter(f"{{{A}}}endParaRPr")):
                rpr = r if etree.QName(r).localname == "endParaRPr" else r.find(f"{{{A}}}rPr")
                if rpr is None:
                    rpr = etree.Element(f"{{{A}}}rPr"); r.insert(0, rpr)
                if rpr.get("sz") is None:
                    rpr.set("sz", d.get("sz") if d is not None and d.get("sz") else "1800")
                for attr in ("b", "i"):
                    if rpr.get(attr) is None and d is not None and d.get(attr) is not None: rpr.set(attr, d.get(attr))
                has_fill = any(etree.QName(c).localname in ("solidFill", "gradFill", "noFill") for c in rpr)
                if not has_fill:
                    src = None
                    if d is not None:
                        src = next((c for c in d if etree.QName(c).localname == "solidFill"), None)
                    fill = copy.deepcopy(src) if src is not None else etree.Element(f"{{{A}}}solidFill")
                    if src is None:
                        fill.append(copy.deepcopy(style_color) if style_color is not None else etree.Element(f"{{{A}}}srgbClr", val=default_color))
                    # solidFill must come after ln and before effects/latin in rPr
                    ln = rpr.find(f"{{{A}}}ln")
                    (ln.addnext(fill) if ln is not None else rpr.insert(0, fill))
                lat = rpr.find(f"{{{A}}}latin")
                if lat is None:
                    lat = etree.Element(f"{{{A}}}latin")
                    after = [c for c in rpr if etree.QName(c).localname in ("ln", "solidFill", "gradFill", "noFill", "effectLst", "highlight")]
                    (after[-1].addnext(lat) if after else rpr.insert(0, lat))
                lat.set("typeface", FONT)
                for k in ("ea", "cs"):
                    e = rpr.find(f"{{{A}}}{k}")
                    if e is not None and e.get("typeface", "").startswith("+"): e.set("typeface", FONT)

def port(src_slide, dst_prs, skip=(), bg="FFFFFF", font=None):
    """Append a clean slide (Blank layout, flat background) carrying src_slide's shapes except those named in `skip`."""
    global FONT
    if font: FONT = font
    colors = theme_colors(src_slide)
    blank = next(l for l in dst_prs.slide_layouts if l.name == "Blank")
    new = dst_prs.slides.add_slide(blank)
    for sh in list(new.shapes): sh._element.getparent().remove(sh._element)
    new.background.fill.solid(); new.background.fill.fore_color.rgb = __import__("pptx").dml.color.RGBColor.from_string(bg)
    rid_map = {}
    for rid, rel in src_slide.part.rels.items():
        rt = rel.reltype
        if rel.is_external:
            rid_map[rid] = new.part.relate_to(rel.target_ref, rt, is_external=True); continue
        if not rt.endswith("/image"): continue
        tp = rel.target_part
        if tp.content_type == "image/svg+xml":
            part = Part(dst_prs.part.package.next_partname("/ppt/media/image%d.svg"), tp.content_type, dst_prs.part.package, tp.blob)
            rid_map[rid] = new.part.relate_to(part, rt)
        else:
            _, rid_map[rid] = new.part.get_or_add_image_part(io.BytesIO(tp.blob))
    tree = new.shapes._spTree
    for el in src_slide.shapes._spTree.iterchildren():
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")): continue
        nm = el.find(".//" + qn("p:cNvPr"))
        if nm is not None and nm.get("name") in skip: continue
        c = copy.deepcopy(el)
        if c.find(".//" + qn("p:ph")) is not None:
            raise ValueError(f"placeholder {nm.get('name')!r} must be skipped or converted")
        _bake_text(c, colors["tx1"]); _resolve_scheme(c, colors)
        tree.append(c)
    for node in tree.iter():
        for a in ("embed", "link", "id"):
            v = node.get(R + a)
            if v in rid_map: node.set(R + a, rid_map[v])
    if src_slide.has_notes_slide and src_slide.notes_slide.notes_text_frame is not None:
        t = src_slide.notes_slide.notes_text_frame.text
        if t.strip() and new.notes_slide.notes_text_frame is not None: new.notes_slide.notes_text_frame.text = t
    return new
