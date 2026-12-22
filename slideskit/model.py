"""The slides, in points (1/72 inch). 16:9 slides are 960 x 540 points (PowerPoint's 13.33 x 7.5 inch)."""
import copy
import uuid

SIZES = {"Wide 16:9": (960.0, 540.0), "Standard 4:3": (720.0, 540.0), "Upright 9:16": (540.0, 960.0),
         "A4 landscape": (841.9, 595.3)}

THEMES = {
    # name: background, title colour, text colour, accent, font
    "Digonto Dusk": ("#1D1548", "#FFE7B0", "#F3EAF7", "#D8456A", "Inter"),
    "Night Sky": ("#0B1030", "#C9C6FF", "#F0F1FA", "#8C7CF0", "Inter"),
    "Clean White": ("#FFFFFF", "#1A1A2E", "#33334D", "#D8456A", "Inter"),
    "Paper": ("#F7F3EA", "#3B2F2F", "#4A4040", "#C77D0A", "Georgia"),
    "Ocean": ("#0E3B4F", "#FFFFFF", "#DDEFF5", "#3FC1C9", "Inter"),
    "Forest": ("#14281D", "#E8F5E9", "#C8E6C9", "#7FD18B", "Inter"),
}


def new_id():
    return uuid.uuid4().hex[:10]


class Element:
    """kind: text | image | rect | ellipse | rounded"""

    def __init__(self, kind, x=60.0, y=60.0, w=400.0, h=80.0, **kw):
        self.id = new_id()
        self.kind = kind
        self.x, self.y, self.w, self.h = float(x), float(y), float(w), float(h)
        self.text = kw.get("text", "")
        self.font = kw.get("font", "")
        self.size = float(kw.get("size", 24))
        self.bold = bool(kw.get("bold", False))
        self.italic = bool(kw.get("italic", False))
        self.color = kw.get("color", "#000000")
        self.align = kw.get("align", "left")              # left | center | right
        self.valign = kw.get("valign", "top")             # top | middle | bottom
        self.fill = kw.get("fill", "")                   # "" = none
        self.line = kw.get("line", "")
        self.line_w = float(kw.get("line_w", 0))
        self.image = kw.get("image", b"")                 # picture bytes
        self.role = kw.get("role", "")                    # title | body | "" (layouts)
        self.rotation = float(kw.get("rotation", 0))

    def to_dict(self):
        import base64
        d = dict(self.__dict__)
        d["image"] = base64.b64encode(d["image"] or b"").decode()
        return d

    @classmethod
    def from_dict(cls, d):
        e = cls(d.get("kind", "text"))
        e.__dict__.update(d)
        if isinstance(e.image, str) and e.image:
            import base64
            e.image = base64.b64decode(e.image)
        return e

    def copy(self):
        e = copy.deepcopy(self)
        e.id = new_id()
        return e


class Slide:
    def __init__(self):
        self.id = new_id()
        self.background = "#FFFFFF"
        self.bg_image = b""
        self.elements = []
        self.notes = ""
        self.layout = "Blank"

    def copy(self):
        s = copy.deepcopy(self)
        s.id = new_id()
        for e in s.elements:
            e.id = new_id()
        return s

    def to_dict(self):
        import base64
        return {"background": self.background, "bg_image": base64.b64encode(self.bg_image).decode(),
                "notes": self.notes, "layout": self.layout, "elements": [e.to_dict() for e in self.elements]}

    @classmethod
    def from_dict(cls, d):
        import base64
        s = cls()
        s.background = d.get("background", "#FFFFFF")
        s.bg_image = base64.b64decode(d.get("bg_image", "")) if d.get("bg_image") else b""
        s.notes = d.get("notes", "")
        s.layout = d.get("layout", "Blank")
        s.elements = [Element.from_dict(x) for x in d.get("elements", [])]
        return s


class Deck:
    def __init__(self, size=SIZES["Wide 16:9"]):
        self.width, self.height = size
        self.slides = []
        self.theme = "Clean White"

    def snapshot(self):
        return {"w": self.width, "h": self.height, "theme": self.theme, "slides": [s.to_dict() for s in self.slides]}

    def restore(self, snap):
        self.width, self.height, self.theme = snap["w"], snap["h"], snap.get("theme", "Clean White")
        self.slides = [Slide.from_dict(d) for d in snap["slides"]]

    def theme_colours(self):
        return THEMES.get(self.theme, THEMES["Clean White"])

    def new_slide(self, layout="Title and text", at=None):
        bg, title_c, text_c, accent, font = self.theme_colours()
        W, H = self.width, self.height
        s = Slide()
        s.background = bg
        s.layout = layout
        m = W * 0.07
        if layout == "Title":
            s.elements = [Element("text", m, H * 0.33, W - 2 * m, H * 0.2, text="Your title", size=H / 10,
                                  bold=True, color=title_c, font=font, align="center", valign="middle", role="title"),
                          Element("text", m, H * 0.56, W - 2 * m, H * 0.1, text="Subtitle", size=H / 22,
                                  color=text_c, font=font, align="center", role="body"),
                          Element("rect", W * 0.42, H * 0.53, W * 0.16, 4, fill=accent)]
        elif layout == "Title and text":
            s.elements = [Element("text", m, H * 0.07, W - 2 * m, H * 0.14, text="Title", size=H / 14, bold=True,
                                  color=title_c, font=font, valign="middle", role="title"),
                          Element("text", m, H * 0.26, W - 2 * m, H * 0.64,
                                  text="• First point\n• Second point\n• Third point", size=H / 22, color=text_c,
                                  font=font, role="body")]
        elif layout == "Two columns":
            cw = (W - 3 * m) / 2
            s.elements = [Element("text", m, H * 0.07, W - 2 * m, H * 0.14, text="Title", size=H / 14, bold=True,
                                  color=title_c, font=font, valign="middle", role="title"),
                          Element("text", m, H * 0.26, cw, H * 0.64, text="• Left side", size=H / 24, color=text_c,
                                  font=font, role="body"),
                          Element("text", 2 * m + cw, H * 0.26, cw, H * 0.64, text="• Right side", size=H / 24,
                                  color=text_c, font=font, role="body")]
        elif layout == "Picture and text":
            s.elements = [Element("text", m, H * 0.07, W - 2 * m, H * 0.14, text="Title", size=H / 14, bold=True,
                                  color=title_c, font=font, valign="middle", role="title"),
                          Element("rect", m, H * 0.26, W * 0.42, H * 0.64, fill=accent, text="", role="picture"),
                          Element("text", W * 0.55, H * 0.26, W * 0.38, H * 0.64, text="Say something about the "
                                  "picture.", size=H / 24, color=text_c, font=font, role="body")]
        elif layout == "Big number":
            s.elements = [Element("text", m, H * 0.18, W - 2 * m, H * 0.4, text="42 %", size=H / 4, bold=True,
                                  color=accent, font=font, align="center", valign="middle", role="title"),
                          Element("text", m, H * 0.62, W - 2 * m, H * 0.12, text="what the number means",
                                  size=H / 20, color=text_c, font=font, align="center", role="body")]
        elif layout == "Section":
            s.elements = [Element("rect", 0, 0, W * 0.04, H, fill=accent),
                          Element("text", m * 1.4, H * 0.38, W - 3 * m, H * 0.2, text="Part 2", size=H / 9,
                                  bold=True, color=title_c, font=font, valign="middle", role="title")]
        if at is None:
            self.slides.append(s)
        else:
            self.slides.insert(at, s)
        return s

    def apply_theme(self, name):
        """new colours and font for every slide (pictures and your own colours on shapes stay)"""
        old = self.theme_colours()
        self.theme = name
        bg, title_c, text_c, accent, font = self.theme_colours()
        for s in self.slides:
            if s.background.upper() == old[0].upper() or not s.bg_image:
                s.background = bg
            for e in s.elements:
                if e.kind == "text":
                    if e.role == "title" or e.color.upper() == old[1].upper():
                        e.color = title_c if e.role == "title" or e.color.upper() == old[1].upper() else e.color
                    elif e.color.upper() in (old[2].upper(), "#000000"):
                        e.color = text_c
                    if e.color.upper() == old[3].upper():
                        e.color = accent
                    if not e.font or e.font == old[4]:
                        e.font = font
                elif e.fill and e.fill.upper() == old[3].upper():
                    e.fill = accent
