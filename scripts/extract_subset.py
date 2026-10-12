#!/usr/bin/env python3
"""Extract subset of slides from template into new pptx, in custom order.

Approach: open template, fill selected slides, then remove non-selected slides
and reorder via sldIdLst manipulation + drop_rel for cleanup.
"""
import json, os, sys, tempfile
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from paths import (TEMPLATE_PPTX, SLOT_INDEX_JSON, MERGED_SLOT_INDEX,
                   BUSINESS_PPTX, BUSINESS_SLOT_INDEX)

# Import shared color map for icon cleanup
sys.path.insert(0, os.path.join(os.path.dirname(__file__), 'recolor'))
from color_map import is_chromatic_non_red, map_icon_color

# Two separate things, deliberately not the same number:
#   MIN_FONT_PT            machine guard. Below roughly 8pt text is unreadable
#                          anyway, so this is the hard stop for auto-shrink.
#   DEFAULT_FONT_FLOOR_PT  design floor. The house rule is 10pt for everything,
#                          with a short allowlist of exceptions (dense name
#                          lists, >=5-column grids). Anything auto-shrunk below
#                          this is reported by build_deck so the exception has
#                          to be acknowledged rather than quietly shipped.
# Raising the machine guard to 10 would make dense template pages overflow
# instead of shrinking, which is worse than the thing it fixes.
MIN_FONT_PT = 8
DEFAULT_FONT_FLOOR_PT = 10

# Slots auto-shrunk below DEFAULT_FONT_FLOOR_PT: (slide_idx, slot_name, pt)
_BELOW_FLOOR = []

# Min line spacing — paragraph lnSpc spcPct val (1.1 = 110000)
MIN_LINE_SPACING_PCT = 110000

# Default fonts
LATIN_FONT = "Arial"
EAST_ASIAN_FONT = "Microsoft YaHei"

# Light-grey fills to replace with white (large background blocks)
GREY_FILLS_TO_WHITEN = {"D5D6DA", "F2F2F2", "EFEFEF", "E6E6E6", "FAFAFA",
                        "DCDCDC", "DDE1E6", "D9D9D9", "E0E0E0", "D0D0D0",
                        "F2F5F6"}


def load_slot_index():
    with open(SLOT_INDEX_JSON) as f:
        return {s["slide_idx"]: s for s in json.load(f)}


def _force_font(run, src_run=None):
    """Set Microsoft YaHei (east asian) + Arial (latin) on run.

    Also enforce minimum font size MIN_FONT_PT.
    """
    rPr = run._r.get_or_add_rPr()
    # Latin + East Asian + Complex Script font children
    from lxml import etree
    nsmap = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for tag, name in [("a:latin", LATIN_FONT), ("a:ea", EAST_ASIAN_FONT), ("a:cs", LATIN_FONT)]:
        existing = rPr.find(tag, nsmap)
        if existing is not None:
            rPr.remove(existing)
        el = etree.SubElement(rPr, "{http://schemas.openxmlformats.org/drawingml/2006/main}" + tag.split(":")[1])
        el.set("typeface", name)
    # Enforce min font size
    if src_run is not None and src_run.font.size:
        size_pt = max(MIN_FONT_PT, int(src_run.font.size.pt))
        run.font.size = Pt(size_pt)
    elif run.font.size:
        size_pt = max(MIN_FONT_PT, int(run.font.size.pt))
        run.font.size = Pt(size_pt)


def replace_text_preserve_format(shape, new_text):
    if not shape.has_text_frame:
        return False
    tf = shape.text_frame
    first_para = tf.paragraphs[0]
    first_run = first_para.runs[0] if first_para.runs else None

    for _ in range(len(tf.paragraphs) - 1):
        p = tf.paragraphs[-1]._p
        p.getparent().remove(p)

    p = tf.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)

    lines = str(new_text).split("\n")
    for i, line in enumerate(lines):
        target_p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = target_p.add_run()
        run.text = line
        if first_run is not None:
            if first_run.font.size:
                run.font.size = first_run.font.size
            if first_run.font.bold is not None:
                run.font.bold = first_run.font.bold
            if first_run.font.color and first_run.font.color.type is not None:
                try:
                    run.font.color.rgb = first_run.font.color.rgb
                except (AttributeError, TypeError):
                    pass
        _force_font(run, first_run)
    return True


def auto_shrink(shape, original_max_chars, new_text):
    """Shrink text that overflows its slot, down to MIN_FONT_PT.

    Returns the smallest size it set, or None when nothing was shrunk — the
    caller records anything below DEFAULT_FONT_FLOOR_PT so a sub-10pt page has
    to be declared instead of slipping through.
    """
    if not shape.has_text_frame or not original_max_chars:
        return None
    new_len = len(new_text)
    if new_len <= original_max_chars * 1.1:
        return None
    ratio = max(original_max_chars / new_len, 0.6)
    smallest = None
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size:
                new_size = max(MIN_FONT_PT, int(r.font.size.pt * ratio))
                smallest = new_size if smallest is None else min(smallest, new_size)
                r.font.size = Pt(new_size)
    return smallest


def _is_logo_picture(shape, slide_w, slide_h):
    """Detect DNAPPT/THINKERGEEK logo by position+size signature.

    Top-right corner: x_ratio 0.78–0.88, y_ratio < 0.10, width 1.8–2.6in,
    height 0.30–0.60in.
    """
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
        return False
    if shape.left is None or shape.top is None or shape.width is None:
        return False
    x_ratio = shape.left / slide_w
    y_ratio = shape.top / slide_h
    w_in = Emu(shape.width).inches
    h_in = Emu(shape.height).inches if shape.height else 0
    return (0.78 <= x_ratio <= 0.88
            and y_ratio < 0.10
            and 1.8 <= w_in <= 2.6
            and 0.30 <= h_in <= 0.60)


def strip_logos(slide, slide_w, slide_h):
    """Remove DNAPPT logo pictures from slide."""
    to_remove = [s for s in slide.shapes if _is_logo_picture(s, slide_w, slide_h)]
    for shape in to_remove:
        sp = shape._element
        sp.getparent().remove(sp)


def _whiten_grey_fills(shape):
    """Replace light-grey solid fills with white. Recurse into groups."""
    # Group shape: recurse
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            _whiten_grey_fills(child)
        return
    # Skip pictures
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return
    if not hasattr(shape, "fill"):
        return
    try:
        fill = shape.fill
        if fill.type is None:
            return
        # Only solid fills
        from pptx.enum.dml import MSO_FILL_TYPE
        if fill.type != MSO_FILL_TYPE.SOLID:
            return
        rgb = fill.fore_color.rgb
        if rgb is None:
            return
        hex_str = str(rgb).upper()
        if hex_str in GREY_FILLS_TO_WHITEN:
            fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    except (AttributeError, TypeError, ValueError):
        return


def whiten_slide_greys(slide):
    """Whiten grey fills on all shapes in slide."""
    for shape in slide.shapes:
        _whiten_grey_fills(shape)


def _force_fonts_recurse(shape):
    """Walk shape (recurse into groups), force YaHei/Arial + min font size."""
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            _force_fonts_recurse(child)
        return
    if not shape.has_text_frame:
        return
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            _force_font(run)


def force_fonts_all(slide):
    """Force Microsoft YaHei + Arial + min 8pt on every run of every shape."""
    for shape in slide.shapes:
        _force_fonts_recurse(shape)
    # XML-level sweep: catch endParaRPr/defRPr/lstStyle font tags
    _force_fonts_xml(slide._element)


def _force_fonts_xml(elem):
    """Walk XML tree, override every <a:latin>, <a:ea>, <a:cs> typeface.

    Also clamp `sz` attribute on rPr/defRPr/endParaRPr to >= MIN_FONT_PT*100 (sz is hundredths-pt).
    Also enforce line spacing >= MIN_LINE_SPACING_PCT (1.1x) on every <a:pPr>.
    """
    NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for tag, target in [("latin", LATIN_FONT), ("ea", EAST_ASIAN_FONT), ("cs", LATIN_FONT)]:
        for el in elem.iter(NS + tag):
            el.set("typeface", target)
            # strip panose/pitchFamily/charset to avoid font-mapping conflict
            for attr in ("panose", "pitchFamily", "charset"):
                if attr in el.attrib:
                    del el.attrib[attr]
    # Clamp font size on rPr/defRPr/endParaRPr
    for tag in ("rPr", "defRPr", "endParaRPr"):
        for el in elem.iter(NS + tag):
            sz = el.get("sz")
            if sz:
                try:
                    sz_int = int(sz)
                    if sz_int < MIN_FONT_PT * 100:
                        el.set("sz", str(MIN_FONT_PT * 100))
                except ValueError:
                    pass
    # Enforce line spacing on every <a:pPr>
    for pPr in elem.iter(NS + "pPr"):
        _enforce_line_spacing(pPr)


def _enforce_line_spacing(pPr):
    """Ensure pPr has <a:lnSpc><a:spcPct val>=110000/></a:lnSpc>.

    OOXML schema: lnSpc must be first child of pPr (before spcBef/spcAft/buClr...).
    If lnSpc exists with spcPct, bump val to >= MIN_LINE_SPACING_PCT.
    If lnSpc exists with spcPts (absolute), leave as-is (caller chose absolute spacing).
    If missing, insert at index 0.
    """
    from lxml import etree
    NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    lnSpc = pPr.find(NS + "lnSpc")
    if lnSpc is not None:
        spcPct = lnSpc.find(NS + "spcPct")
        if spcPct is not None:
            try:
                val = int(spcPct.get("val", "100000"))
                if val < MIN_LINE_SPACING_PCT:
                    spcPct.set("val", str(MIN_LINE_SPACING_PCT))
            except ValueError:
                spcPct.set("val", str(MIN_LINE_SPACING_PCT))
        # spcPts (absolute) → leave alone
    else:
        lnSpc = etree.SubElement(pPr, NS + "lnSpc")
        spcPct = etree.SubElement(lnSpc, NS + "spcPct")
        spcPct.set("val", str(MIN_LINE_SPACING_PCT))
        # move to first child
        pPr.remove(lnSpc)
        pPr.insert(0, lnSpc)


def _is_inside_text_run(elem):
    """Check if an element is inside rPr/defRPr/endParaRPr (text color context).

    Returns True if the element is a text-color child — skip these.
    """
    import lxml.etree as etree
    NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for tag in ("rPr", "defRPr", "endParaRPr"):
        if elem.tag == NS + tag:
            return True
    parent = elem.getparent()
    while parent is not None:
        if parent.tag in (NS + tag for tag in ("rPr", "defRPr", "endParaRPr")):
            return True
        parent = parent.getparent()
    return False


def _map_srgb_colors_xml(slide_elem):
    """Walk slide XML, replace non-red chromatic srgbClr fills → red family.

    Skips text-run colors (rPr/defRPr/endParaRPr) — those are handled by
    recolor's readability_audit + auto_text_contrast.
    """
    import lxml.etree as etree
    NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    n = 0

    for el in slide_elem.iter(NS + "srgbClr"):
        if _is_inside_text_run(el):
            continue
        val = el.get("val")
        if not val or len(val) != 6:
            continue
        if is_chromatic_non_red(val):
            new = map_icon_color(val)
            if new:
                el.set("val", new)
                n += 1

    # Also handle schemeClr accents (accent2-accent6) that map to non-red.
    # In shape contexts, force accent2-6 → accent1 (brand red).
    for el in slide_elem.iter(NS + "schemeClr"):
        if _is_inside_text_run(el):
            continue
        val = el.get("val")
        if not val:
            continue
        if val.startswith("accent") and val != "accent1":
            el.set("val", "accent1")
            n += 1

    return n


def clean_slide_colors(slide):
    """Clean non-brand-red icon colors from a slide's XML."""
    return _map_srgb_colors_xml(slide._element)


def fill_slide(prs, slide_idx, fields, slot_index):
    """Fill one slide's slots. Returns [(slot_name, status), ...].

    Statuses match fill_template.fill_slide (ok / unknown_slot / out_of_range /
    no_text_frame) so callers can report what never landed. The statuses used to
    be dropped on the floor here, which meant a slot_index that had drifted from
    the template produced a deck with silently unfilled fields and no signal at
    all — build_deck aggregates these and warns once.
    """
    slide = prs.slides[slide_idx]
    shapes = list(slide.shapes)
    slots = slot_index[slide_idx]["slots"]
    results = []
    for slot_name, new_text in fields.items():
        slot = slots.get(slot_name)
        if not slot:
            results.append((slot_name, "unknown_slot"))
            continue
        shape_idx = slot["shape_idx"]
        if shape_idx >= len(shapes):
            results.append((slot_name, "out_of_range"))
            continue
        shape = shapes[shape_idx]
        if not shape.has_text_frame:
            results.append((slot_name, "no_text_frame"))
            continue
        replace_text_preserve_format(shape, new_text)
        smallest = auto_shrink(shape, slot["max_chars"], new_text)
        if smallest is not None and smallest < DEFAULT_FONT_FLOOR_PT:
            _BELOW_FLOOR.append((slide_idx, slot_name, smallest))
        results.append((slot_name, "ok"))
    return results


def extract_subset(prs, keep_indices):
    """Keep only slides at keep_indices, in that order. In-place modification.

    Uses sldIdLst manipulation. Drops rels for removed slides.
    """
    sldIdLst = prs.slides._sldIdLst
    slide_elems = list(sldIdLst)

    # 1. detach all slide elements
    for s in slide_elems:
        sldIdLst.remove(s)

    # 2. drop relationships for slides NOT kept
    keep_set = set(keep_indices)
    rIds_to_drop = [s.rId for i, s in enumerate(slide_elems) if i not in keep_set]
    for rId in rIds_to_drop:
        prs.part.drop_rel(rId)

    # 3. re-append kept slides in requested order
    for idx in keep_indices:
        sldIdLst.append(slide_elems[idx])


def build_deck(plan, output_path, strip_logo=True, whiten_greys=False):
    """Build pptx from plan = list of {slide_idx, fields}.

    plan order = output order.
    strip_logo: remove top-right DNAPPT logo from kept slides.
    whiten_greys: replace light-grey solid fills with white. Off by default —
        grey card fills (D3D6D9) are a legitimate part of the palette,
        especially when recolouring a deck that already uses them, and
        rewriting them to white was silently restyling other people's pages.
        Turn it on when you are deliberately flattening a deck to white.

    Supports multi-template: slides with _source='business' come from
    template-096.pptx, mapped back to their original 0-based indices.
    Standard slides (< 191) come from template-101.pptx.
    """
    # Load merged slot index for _source lookup
    with open(MERGED_SLOT_INDEX) as f:
        merged_idx = {s["slide_idx"]: s for s in json.load(f)}
    # Also load per-template slot indices for fill_slide (indexed 0-based)
    std_slot_idx = load_slot_index()
    with open(BUSINESS_SLOT_INDEX) as f:
        biz_slot_idx = {s["slide_idx"]: s for s in json.load(f)}

    # Phase 1: split plan by template source
    std_plan = []  # (original_sid, fields)
    biz_plan = []  # (original_biz_sid, fields)

    for entry in plan:
        sid = entry["slide_idx"]
        src = merged_idx.get(sid, {}).get("_source", "standard")
        if src == "business":
            # Map back to 0-based: business slides are at offset 191+
            biz_sid = sid - 191
            biz_plan.append((biz_sid, entry.get("fields", {}), entry))
        else:
            std_plan.append((sid, entry.get("fields", {}), entry))

    unfilled = []  # (template, slide_idx, slot_name, status)

    # Phase 2: process standard slides if any
    if std_plan:
        prs_std = Presentation(TEMPLATE_PPTX)
        slide_w = prs_std.slide_width
        slide_h = prs_std.slide_height
        std_order = []

        for sid, fields, entry in std_plan:
            if fields:
                for slot_name, status in fill_slide(prs_std, sid, fields, std_slot_idx):
                    if status != "ok":
                        unfilled.append(("standard", sid, slot_name, status))
            std_order.append(sid)

        for slide in prs_std.slides:
            if strip_logo:
                strip_logos(slide, slide_w, slide_h)
            if whiten_greys:
                whiten_slide_greys(slide)
            clean_slide_colors(slide)
            force_fonts_all(slide)

        extract_subset(prs_std, std_order)
    else:
        prs_std = None

    # Phase 3: process business slides if any
    if biz_plan:
        prs_biz = Presentation(BUSINESS_PPTX)
        slide_w = prs_biz.slide_width
        slide_h = prs_biz.slide_height
        biz_order = []

        for sid, fields, entry in biz_plan:
            if fields:
                for slot_name, status in fill_slide(prs_biz, sid, fields, biz_slot_idx):
                    if status != "ok":
                        unfilled.append(("business", sid, slot_name, status))
            biz_order.append(sid)

        for slide in prs_biz.slides:
            if strip_logo:
                strip_logos(slide, slide_w, slide_h)
            if whiten_greys:
                whiten_slide_greys(slide)
            clean_slide_colors(slide)
            force_fonts_all(slide)

        extract_subset(prs_biz, biz_order)
    else:
        prs_biz = None

    # One summary block rather than a line per miss: a drifted slot_index misses
    # whole pages at a time, and a warning per field would bury the signal it is
    # trying to raise.
    if unfilled:
        print(
            f"WARNING: {len(unfilled)} field(s) never written — slot_index has "
            f"drifted from the template. Missing from {output_path}:",
            file=sys.stderr,
        )
        for tmpl, sid, slot_name, status in unfilled:
            print(f"  {tmpl} slide {sid}  slot '{slot_name}'  ({status})", file=sys.stderr)

    # Sub-10pt is allowed (dense name lists, >=5-column grids) but has to be
    # declared, not discovered later in a projector. One block per build.
    if _BELOW_FLOOR:
        print(
            f"NOTE: {len(_BELOW_FLOOR)} slot(s) auto-shrunk below the "
            f"{DEFAULT_FONT_FLOOR_PT}pt house floor. 8-9pt is only acceptable for "
            f"dense name lists and >=5-column grids — list these in the review:",
            file=sys.stderr,
        )
        for sid, slot_name, pt in _BELOW_FLOOR:
            print(f"  slide {sid}  slot '{slot_name}'  → {pt}pt", file=sys.stderr)

    # Phase 4: merge results in plan order
    if prs_std is not None and prs_biz is not None:
        merged_path = _merge_presentations(prs_std, prs_biz, plan, merged_idx)
        import shutil
        shutil.copy2(merged_path, output_path)
        return len(Presentation(output_path).slides)
    elif prs_std is not None:
        prs_std.save(output_path)
        return len(prs_std.slides)
    elif prs_biz is not None:
        prs_biz.save(output_path)
        return len(prs_biz.slides)
    else:
        return 0


def _merge_presentations(dest_prs, src_prs, plan, merged_idx):
    """Merge business slides from src_prs into standard dest_prs, output in plan order.

    For each business slide, copies the transitive closure of parts it
    references — notesSlides, media, charts, embeddings — into the standard
    package under collision-free names, rewriting every relationship target.
    Shared infrastructure (slideLayouts, masters, themes) binds to the
    standard package's own parts. Slide display order is taken from each
    presentation's sldIdLst, not from slide-partname arithmetic, so curated
    templates whose slide partnames are non-contiguous merge correctly.

    Returns the path of the merged pptx.
    """
    import tempfile, re, shutil, zipfile, posixpath
    from xml.etree import ElementTree as ET

    PKG_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
    SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
    # Relationship types pointing at shared infrastructure: bind to dest, never copy.
    DEST_BOUND = {"slideLayout", "slideMaster", "notesMaster", "theme",
                  "tableStyles", "presProps", "viewProps"}

    tmp = tempfile.mkdtemp()
    d_path = os.path.join(tmp, "dest.pptx")
    s_path = os.path.join(tmp, "src.pptx")
    dest_prs.save(d_path)
    src_prs.save(s_path)

    d_dir = os.path.join(tmp, "d")
    s_dir = os.path.join(tmp, "s")
    os.makedirs(d_dir); os.makedirs(s_dir)
    with zipfile.ZipFile(d_path) as z: z.extractall(d_dir)
    with zipfile.ZipFile(s_path) as z: z.extractall(s_dir)

    def abspart(root_dir, part):
        return os.path.join(root_dir, *part.split("/"))

    def rels_path_of(part):
        """OPC rels path: ppt/slides/slide1.xml -> ppt/slides/_rels/slide1.xml.rels"""
        d, b = posixpath.dirname(part), posixpath.basename(part)
        return posixpath.join(d, "_rels", b + ".rels") if d else posixpath.join("_rels", b + ".rels")

    def parse_rels(rels_abs):
        if not os.path.exists(rels_abs):
            return []
        return [{"id": rel.get("Id"), "type": rel.get("Type", ""),
                 "target": rel.get("Target", ""), "mode": rel.get("TargetMode", "Internal")}
                for rel in ET.parse(rels_abs).getroot()]

    def slide_order_of(root_dir):
        """Slide partnames (relative to package root) in sldIdLst display order."""
        pres = open(abspart(root_dir, "ppt/presentation.xml"), encoding="utf-8").read()
        rids = re.findall(r'<p:sldId\b[^>]*r:id="(rId\d+)"', pres)
        relmap = {r["id"]: r["target"]
                  for r in parse_rels(abspart(root_dir, "ppt/_rels/presentation.xml.rels"))
                  if r["type"].rsplit("/", 1)[-1] == "slide"}
        return [posixpath.normpath(posixpath.join("ppt", relmap[rid]))
                for rid in rids if rid in relmap]

    # ── Slide display order of each package (before mutating presentation.xml) ──
    std_parts = slide_order_of(d_dir)
    biz_parts = slide_order_of(s_dir)

    # ── Content-type lookup from the business package ──
    src_default_ct, src_override_ct = {}, {}
    for el in ET.parse(abspart(s_dir, "[Content_Types].xml")).getroot():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "Default":
            src_default_ct[el.get("Extension").lower()] = el.get("ContentType")
        elif tag == "Override":
            src_override_ct[el.get("PartName")] = el.get("ContentType")

    d_ct_path = abspart(d_dir, "[Content_Types].xml")
    d_ct = open(d_ct_path, encoding="utf-8").read()
    have_default = {e.lower() for e in re.findall(r'<Default Extension="([^"]+)"', d_ct)}
    have_override = set(re.findall(r'<Override PartName="([^"]+)"', d_ct))
    add_defaults, add_overrides = {}, {}

    def register_ct(src_part, dest_part):
        """Ensure the dest package declares a content type for the copied part."""
        if ("/" + src_part) in src_override_ct:
            pn = "/" + dest_part
            if pn not in have_override:
                add_overrides[pn] = src_override_ct["/" + src_part]
        else:
            ext = dest_part.rsplit(".", 1)[-1].lower()
            if ext not in have_default and ext not in add_defaults:
                ct = src_default_ct.get(ext)
                if ct:
                    add_defaults[ext] = ct

    # ── Collision-free partname allocation in the dest package ──
    allocated = set()

    def alloc_name(src_part):
        d, b = posixpath.dirname(src_part), posixpath.basename(src_part)
        m = re.match(r"(.*?)(\d+)(\.[^.]+)$", b)
        if m:
            prefix, ext = m.group(1), m.group(3)
        else:
            stem, _, e = b.rpartition(".")
            prefix, ext = (stem or b), ("." + e if e else "")
        mx = 0
        sub = abspart(d_dir, d) if d else d_dir
        if os.path.isdir(sub):
            for fn in os.listdir(sub):
                mm = re.fullmatch(re.escape(prefix) + r"(\d+)" + re.escape(ext), fn)
                if mm:
                    mx = max(mx, int(mm.group(1)))
        n = mx + 1
        while True:
            cand = (d + "/" if d else "") + f"{prefix}{n}{ext}"
            if cand not in allocated and not os.path.exists(abspart(d_dir, cand)):
                allocated.add(cand)
                return cand
            n += 1

    # ── Recursively copy a part and the closure of parts it references ──
    name_map = {}  # src part -> dest part (None = source missing, drop the rel)

    def copy_closure(src_part):
        if src_part in name_map:
            return name_map[src_part]
        src_abs = abspart(s_dir, src_part)
        if not os.path.isfile(src_abs):
            name_map[src_part] = None
            return None
        dest_part = alloc_name(src_part)
        name_map[src_part] = dest_part  # set before recursing — breaks reference cycles
        dest_abs = abspart(d_dir, dest_part)
        os.makedirs(os.path.dirname(dest_abs), exist_ok=True)
        shutil.copy2(src_abs, dest_abs)
        register_ct(src_part, dest_part)

        rels = parse_rels(abspart(s_dir, rels_path_of(src_part)))
        if not rels:
            return dest_part
        src_dir_p, dest_dir_p = posixpath.dirname(src_part), posixpath.dirname(dest_part)
        out_rels = []
        for rel in rels:
            if rel["mode"] == "External":
                out_rels.append(rel)
                continue
            tgt_src = posixpath.normpath(posixpath.join(src_dir_p, rel["target"]))
            type_suffix = rel["type"].rsplit("/", 1)[-1]
            if type_suffix in DEST_BOUND and os.path.exists(abspart(d_dir, tgt_src)):
                out_rels.append({**rel, "target": posixpath.relpath(tgt_src, dest_dir_p)})
                continue
            tgt_dest = copy_closure(tgt_src)
            if tgt_dest is None:
                continue  # source part missing — drop the rel rather than dangle
            out_rels.append({**rel, "target": posixpath.relpath(tgt_dest, dest_dir_p)})

        dest_rels_abs = abspart(d_dir, rels_path_of(dest_part))
        os.makedirs(os.path.dirname(dest_rels_abs), exist_ok=True)
        with open(dest_rels_abs, "w", encoding="utf-8") as f:
            f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n')
            f.write(f'<Relationships xmlns="{PKG_RELS_NS}">')
            for rel in out_rels:
                mode = ' TargetMode="External"' if rel["mode"] == "External" else ""
                f.write(f'<Relationship Id="{rel["id"]}" Type="{rel["type"]}" '
                        f'Target="{rel["target"]}"{mode}/>')
            f.write("</Relationships>")
        return dest_part

    biz_dest = [copy_closure(p) for p in biz_parts]

    # ── Register copied business slides in presentation.xml.rels ──
    d_pres_rels_abs = abspart(d_dir, "ppt/_rels/presentation.xml.rels")
    d_pres_rels = open(d_pres_rels_abs, encoding="utf-8").read()
    used_rids = [int(x) for x in re.findall(r'Id="rId(\d+)"', d_pres_rels)]
    next_rid = (max(used_rids) + 1) if used_rids else 1

    part_to_rid = {}
    for rel in parse_rels(d_pres_rels_abs):
        if rel["type"].rsplit("/", 1)[-1] == "slide":
            part_to_rid[posixpath.normpath(posixpath.join("ppt", rel["target"]))] = rel["id"]

    new_rels = []
    for bp in biz_dest:
        if bp is None or bp in part_to_rid:
            continue
        rid = f"rId{next_rid}"; next_rid += 1
        part_to_rid[bp] = rid
        new_rels.append(f'<Relationship Id="{rid}" Type="{SLIDE_REL_TYPE}" '
                        f'Target="{posixpath.relpath(bp, "ppt")}"/>')
    if new_rels:
        d_pres_rels = d_pres_rels.replace("</Relationships>", "".join(new_rels) + "</Relationships>")
        with open(d_pres_rels_abs, "w", encoding="utf-8") as f:
            f.write(d_pres_rels)

    # ── Rebuild sldIdLst in plan order ──
    # Each plan entry is standard or business; the Nth entry of a kind maps to
    # the Nth slide of that package's display order (set by extract_subset).
    std_i = biz_i = 0
    final_order = []
    for entry in plan:
        is_biz = merged_idx.get(entry["slide_idx"], {}).get("_source") == "business"
        if is_biz:
            if biz_i < len(biz_dest):
                final_order.append(biz_dest[biz_i])
            biz_i += 1
        else:
            if std_i < len(std_parts):
                final_order.append(std_parts[std_i])
            std_i += 1

    sld_entries = []
    sid_counter = 256
    for part in final_order:
        rid = part_to_rid.get(part)
        if rid is None:
            continue
        sld_entries.append(f'<p:sldId id="{sid_counter}" r:id="{rid}"/>')
        sid_counter += 1

    pres_path = abspart(d_dir, "ppt/presentation.xml")
    pres = open(pres_path, encoding="utf-8").read()
    pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>",
                  "<p:sldIdLst>" + "".join(sld_entries) + "</p:sldIdLst>",
                  pres, flags=re.DOTALL)
    with open(pres_path, "w", encoding="utf-8") as f:
        f.write(pres)

    # ── Apply content-type additions ──
    inserts = "".join(f'<Default Extension="{e}" ContentType="{c}"/>'
                      for e, c in add_defaults.items())
    inserts += "".join(f'<Override PartName="{p}" ContentType="{c}"/>'
                       for p, c in add_overrides.items())
    if inserts:
        d_ct = d_ct.replace("</Types>", inserts + "</Types>")
        with open(d_ct_path, "w", encoding="utf-8") as f:
            f.write(d_ct)

    # ── Repack ──
    merged_path = os.path.join(tmp, "merged.pptx")
    with zipfile.ZipFile(merged_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for root, _, files in os.walk(d_dir):
            for fn in files:
                fp = os.path.join(root, fn)
                zout.write(fp, os.path.relpath(fp, d_dir))

    return merged_path


def main():
    """Demo: BW150 mini-report, 5 slides."""
    plan = [
        {
            "slide_idx": 0,
            "fields": {
                "title": "海光DCU性能分析报告",
                "subtitle_1": "汇报人  陆天舒      2026年5月",
            },
        },
        {
            "slide_idx": 1,
            "fields": {
                "title": "目录 · CONTENTS",
                "toc_item_1": "BW系列性能概览\nBW150/1000/1100/100横向对比",
                "toc_item_2": "大模型推理基准测试\nLLaMA/Qwen/DeepSeek结果",
                "toc_item_3": "瓶颈分析与优化路径\n显存带宽与算力利用率",
                "toc_item_4": "下一代规划\nBW200预研与目标",
            },
        },
        {
            "slide_idx": 7,
            "fields": {
                "title": "BW150大模型推理性能突破",
                "kpi_value_1": "76%",
                "kpi_value_2": "65%",
                "kpi_value_3": "92%",
                "kpi_value_4": "88%",
            },
        },
        {
            "slide_idx": 50,
            "fields": {
                "title": "BW系列产品落地路径",
                "subtitle_1": "DCU生态推进核心目标",
            },
        },
        {
            "slide_idx": 95,
            "fields": {
                "title": "DCU生态再加速，国产算力新篇章",
            },
        },
    ]

    out = os.path.join(tempfile.gettempdir(), "bw150_subset.pptx")
    n = build_deck(plan, out)
    print(f"saved: {out}")
    print(f"slides in output: {n}")


if __name__ == "__main__":
    main()
