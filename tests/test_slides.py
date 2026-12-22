"""Slides: every layout -> PowerPoint -> back (same shapes, text, notes, colours), pictures, PDF export, themes."""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from PySide6.QtCore import QBuffer, QByteArray, QIODevice  # noqa: E402
from PySide6.QtGui import QColor, QImage  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

app = QApplication([])
from slideskit import model, pptx_io, render  # noqa: E402

tmp = tempfile.mkdtemp()
d = model.Deck()
d.theme = "Digonto Dusk"
for lay in ("Title", "Title and text", "Two columns", "Picture and text", "Big number", "Section"):
    d.new_slide(lay)
img = QImage(400, 300, QImage.Format_RGB32)
img.fill(QColor("#3FC1C9"))
ba = QByteArray()
b = QBuffer(ba)
b.open(QIODevice.WriteOnly)
img.save(b, "PNG")
d.slides[3].elements.append(model.Element("image", 500, 150, 300, 220, image=bytes(ba)))
d.slides[1].notes = "Say hello - Grüße"
d.slides[2].elements.append(model.Element("ellipse", 100, 100, 80, 80, fill="#D8456A", line="#FFFFFF", line_w=3))
path = os.path.join(tmp, "t.pptx")
pptx_io.save(d, path)
d2 = pptx_io.load(path)
assert len(d2.slides) == 6 and (d2.width, d2.height) == (960.0, 540.0)
for a, b2 in zip(d.slides, d2.slides):
    ka = [(e.kind, round(e.x), round(e.y), round(e.w), round(e.h), e.text) for e in a.elements]
    kb = [(e.kind, round(e.x), round(e.y), round(e.w), round(e.h), e.text) for e in b2.elements]
    assert ka == kb, (ka, kb)
t = d2.slides[0].elements[0]
assert (t.color, t.align, t.bold, round(t.size)) == ("#FFE7B0", "center", True, 54), (t.color, t.align, t.bold, t.size)
assert d2.slides[0].background == "#1D1548" and d2.slides[1].notes == "Say hello - Grüße"
e = d2.slides[2].elements[-1]
assert (e.kind, e.fill, e.line, round(e.line_w)) == ("ellipse", "#D8456A", "#FFFFFF", 3)
assert d2.slides[3].elements[-1].image[:4] == b"\x89PNG"
d2.apply_theme("Clean White")
assert d2.slides[0].background == "#FFFFFF"
pdf = os.path.join(tmp, "t.pdf")
render.export_pdf(d, pdf)
import re  # noqa: E402
raw = open(pdf, "rb").read()
pages = re.findall(rb"/Type\s*/Page[^s]", raw)
boxes = re.findall(rb"/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)\s*\]", raw)
assert len(pages) == 6, len(pages)
assert boxes and [round(float(v)) for v in boxes[0]] == [960, 540], boxes[:1]
print("slides ok")
