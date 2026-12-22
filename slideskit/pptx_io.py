"""Open and save PowerPoint files (.pptx) with python-pptx (MIT).

Opening reads what most presentations are made of: text boxes and title/body placeholders (first font, size, colour,
bold, alignment of each box), pictures, rectangles / ellipses / rounded boxes with fill and line, grouped shapes,
tables (as text), backgrounds (solid colour or picture) and speaker notes. Saving writes the same things back as plain
PowerPoint shapes, so PowerPoint, Keynote, LibreOffice and Google Slides open it.
"""
import io

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

from .model import Deck, Element, Slide

EMU = 12700                                      # one point


def _pt(v):
    return (v or 0) / EMU


def _hex(rgb):
    return "#" + str(rgb) if rgb is not None else ""


def _colour_of(font_or_fill):
    try:
        c = font_or_fill.color
        if c is not None and c.type is not None and c.rgb is not None:
            return _hex(c.rgb)
    except Exception:  # noqa: BLE001 - theme colours etc.
        pass
    return ""


def _fill(shape):
    try:
        f = shape.fill
        if f.type == MSO_FILL_TYPE.SOLID:
            return _hex(f.fore_color.rgb)
    except Exception:  # noqa: BLE001
        pass
    return ""


def _line(shape):
    try:
        ln = shape.line
        if ln.fill.type == MSO_FILL_TYPE.SOLID:
            return _hex(ln.color.rgb), _pt(ln.width) or 1.0
    except Exception:  # noqa: BLE001
        pass
    return "", 0.0


ALIGN_IN = {PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right", PP_ALIGN.JUSTIFY: "left", PP_ALIGN.LEFT: "left"}
ALIGN_OUT = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
ANCHOR_IN = {MSO_ANCHOR.MIDDLE: "middle", MSO_ANCHOR.BOTTOM: "bottom", MSO_ANCHOR.TOP: "top"}
ANCHOR_OUT = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}


def _text_props(tf, e, default_size):
    lines = []
    first = None
    for p in tf.paragraphs:
        t = "".join(r.text for r in p.runs) if p.runs else p.text
        lines.append(("    " * (p.level or 0)) + t)
        if first is None and (p.runs or t):
            first = p
    e.text = "\n".join(lines).rstrip("\n")
    e.size = default_size
    if first is not None:
        if first.alignment in ALIGN_IN:
            e.align = ALIGN_IN[first.alignment]
        run = first.runs[0] if first.runs else None
        f = run.font if run is not None else first.font
        if f.size:
            e.size = f.size.pt
        if f.name:
            e.font = f.name
        e.bold = bool(f.bold)
        e.italic = bool(f.italic)
        c = _colour_of(f)
        if c:
            e.color = c
    try:
        if tf.vertical_anchor in ANCHOR_IN:
            e.valign = ANCHOR_IN[tf.vertical_anchor]
    except Exception:  # noqa: BLE001
        pass


def _shapes(shapes, out, dx=0.0, dy=0.0, sx=1.0, sy=1.0, text_colour="#000000"):
    for sh in shapes:
        try:
            x = dx + _pt(sh.left) * sx
            y = dy + _pt(sh.top) * sy
            w = _pt(sh.width) * sx
            h = _pt(sh.height) * sy
        except Exception:  # noqa: BLE001
            continue
        st = sh.shape_type
        if st == MSO_SHAPE_TYPE.GROUP:
            # the children are in the group's own coordinates (chOff / chExt)
            xfrm = sh._element.grpSpPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
            cx = cy = 0.0
            cw, ch = w, h
            if xfrm is not None:
                a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                off, ext = xfrm.find(a + "chOff"), xfrm.find(a + "chExt")
                if off is not None and ext is not None:
                    cx, cy = _pt(int(off.get("x"))), _pt(int(off.get("y")))
                    cw, ch = _pt(int(ext.get("cx"))) or w, _pt(int(ext.get("cy"))) or h
            ksx, ksy = (w / cw if cw else 1.0), (h / ch if ch else 1.0)
            _shapes(sh.shapes, out, x - cx * ksx, y - cy * ksy, ksx, ksy, text_colour)
            continue
        if st == MSO_SHAPE_TYPE.PICTURE or (getattr(sh, "is_placeholder", False) and hasattr(sh, "image")):
            try:
                out.append(Element("image", x, y, w, h, image=sh.image.blob))
            except Exception:  # noqa: BLE001
                pass
            continue
        if getattr(sh, "has_table", False) and sh.has_table:
            rows = ["\t".join(c.text for c in r.cells) for r in sh.table.rows]
            out.append(Element("text", x, y, w, h, text="\n".join(rows), size=14 * sy, color=text_colour))
            continue
        kind = "text"
        fill, (line, lw) = "", ("", 0.0)
        if st == MSO_SHAPE_TYPE.AUTO_SHAPE:
            try:
                ast = sh.auto_shape_type
            except Exception:  # noqa: BLE001
                ast = None
            kind = {MSO_AUTO_SHAPE_TYPE.OVAL: "ellipse", MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE: "rounded"}.get(ast,
                                                                                                          "rect")
            fill, (line, lw) = _fill(sh), _line(sh)
        elif st == MSO_SHAPE_TYPE.TEXT_BOX:
            fill, (line, lw) = _fill(sh), _line(sh)
        e = Element(kind, x, y, w, h, fill=fill, line=line, line_w=lw, color=text_colour)
        try:
            e.rotation = float(sh.rotation or 0)
        except Exception:  # noqa: BLE001
            pass
        is_title = False
        if getattr(sh, "is_placeholder", False):
            try:
                is_title = sh.placeholder_format.type in (1, 3, 15)          # TITLE, CENTER_TITLE, VERTICAL_TITLE
            except Exception:  # noqa: BLE001
                pass
            e.role = "title" if is_title else "body"
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            _text_props(sh.text_frame, e, (40.0 if is_title else 22.0) * sy)
            if is_title:
                e.bold = e.bold or False
        if kind == "text" and not e.text.strip() and not e.fill and not e.line:
            continue                                             # empty placeholders
        out.append(e)


def _background(slide):
    try:
        f = slide.background.fill
        if f.type == MSO_FILL_TYPE.SOLID:
            return _hex(f.fore_color.rgb)
    except Exception:  # noqa: BLE001
        pass
    return ""


def load(path):
    prs = Presentation(path)
    deck = Deck((_pt(prs.slide_width), _pt(prs.slide_height)))
    deck.theme = ""
    for sl in prs.slides:
        s = Slide()
        bg = _background(sl) or _background(sl.slide_layout) or _background(sl.slide_layout.slide_master)
        s.background = bg or "#FFFFFF"
        dark = _is_dark(s.background)
        text_colour = "#FFFFFF" if dark else "#000000"
        out = []
        # the pictures and shapes of the layout / master that show on this slide (logos, bars) - under the slide's own
        for src in (sl.slide_layout.slide_master, sl.slide_layout):
            _shapes([x for x in src.shapes if not getattr(x, "is_placeholder", False)], out, text_colour=text_colour)
        _shapes(sl.shapes, out, text_colour=text_colour)
        s.elements = out
        if sl.has_notes_slide:
            s.notes = sl.notes_slide.notes_text_frame.text if sl.notes_slide.notes_text_frame else ""
        s.layout = sl.slide_layout.name or "Imported"
        deck.slides.append(s)
    return deck


def _is_dark(hexcol):
    h = hexcol.lstrip("#")
    if len(h) != 6:
        return False
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return 0.299 * r + 0.587 * g + 0.114 * b < 110


def _rgb(hexcol):
    return RGBColor.from_string(hexcol.lstrip("#").upper()[:6])


def save(deck, path):
    prs = Presentation()
    prs.slide_width = Emu(int(deck.width * EMU))
    prs.slide_height = Emu(int(deck.height * EMU))
    blank = prs.slide_layouts[6]
    for s in deck.slides:
        sl = prs.slides.add_slide(blank)
        if s.bg_image:
            pic = sl.shapes.add_picture(io.BytesIO(s.bg_image), 0, 0, prs.slide_width, prs.slide_height)
            sl.shapes._spTree.remove(pic._element)
            sl.shapes._spTree.insert(2, pic._element)
        elif s.background:
            sl.background.fill.solid()
            sl.background.fill.fore_color.rgb = _rgb(s.background)
        for e in s.elements:
            x, y, w, h = (Emu(int(v * EMU)) for v in (e.x, e.y, max(e.w, 1), max(e.h, 1)))
            if e.kind == "image" and e.image:
                sh = sl.shapes.add_picture(io.BytesIO(e.image), x, y, w, h)
            elif e.kind in ("rect", "ellipse", "rounded"):
                t = {"rect": MSO_AUTO_SHAPE_TYPE.RECTANGLE, "ellipse": MSO_AUTO_SHAPE_TYPE.OVAL,
                     "rounded": MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE}[e.kind]
                sh = sl.shapes.add_shape(t, x, y, w, h)
                if e.fill:
                    sh.fill.solid()
                    sh.fill.fore_color.rgb = _rgb(e.fill)
                else:
                    sh.fill.background()
                if e.line and e.line_w > 0:
                    sh.line.color.rgb = _rgb(e.line)
                    sh.line.width = Pt(e.line_w)
                else:
                    sh.line.fill.background()
                sh.shadow.inherit = False
            else:
                sh = sl.shapes.add_textbox(x, y, w, h)
                if e.fill:
                    sh.fill.solid()
                    sh.fill.fore_color.rgb = _rgb(e.fill)
            if e.rotation:
                sh.rotation = e.rotation
            if e.kind != "image" and (e.text or e.kind == "text"):
                tf = sh.text_frame
                tf.word_wrap = True
                tf.vertical_anchor = ANCHOR_OUT.get(e.valign, MSO_ANCHOR.TOP)
                for k, line in enumerate((e.text or "").split("\n")):
                    p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                    p.alignment = ALIGN_OUT.get(e.align, PP_ALIGN.LEFT)
                    r = p.add_run()
                    r.text = line
                    f = r.font
                    f.size = Pt(max(1.0, e.size))
                    f.bold = e.bold
                    f.italic = e.italic
                    if e.font:
                        f.name = e.font
                    f.color.rgb = _rgb(e.color or "#000000")
        if s.notes:
            sl.notes_slide.notes_text_frame.text = s.notes
    prs.save(path)
