"""Draw a slide with QPainter: the editor, the thumbnails, presenting and the PDF export all use this."""
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPainterPath, QPen, QTextOption

_IMG = {}


def image_of(data):
    key = (len(data), hash(data[:256]), hash(data[-256:]))
    img = _IMG.get(key)
    if img is None:
        img = QImage.fromData(data)
        _IMG[key] = img
        if len(_IMG) > 300:
            _IMG.pop(next(iter(_IMG)))
    return img


def font_for(e, scale):
    f = QFont(e.font) if e.font else QFont()
    f.setPixelSize(max(1, round(e.size * scale)))
    f.setBold(e.bold)
    f.setItalic(e.italic)
    return f


def draw_text(p, e, r, scale):
    if not e.text:
        return
    p.setFont(font_for(e, scale))
    p.setPen(QColor(e.color or "#000000"))
    opt = QTextOption({"left": Qt.AlignLeft, "center": Qt.AlignHCenter, "right": Qt.AlignRight}.get(e.align,
                                                                                                      Qt.AlignLeft))
    opt.setWrapMode(QTextOption.WordWrap)
    pad = 6 * scale
    inner = r.adjusted(pad, pad * 0.6, -pad, -pad * 0.6)
    # vertical position
    br = p.boundingRect(inner, int(opt.alignment()) | Qt.TextWordWrap, e.text)
    if e.valign == "middle":
        inner = QRectF(inner.x(), inner.center().y() - br.height() / 2, inner.width(), br.height())
    elif e.valign == "bottom":
        inner = QRectF(inner.x(), inner.bottom() - br.height(), inner.width(), br.height())
    p.drawText(inner, e.text, opt)


def draw_element(p, e, scale, ox=0.0, oy=0.0):
    r = QRectF(ox + e.x * scale, oy + e.y * scale, e.w * scale, e.h * scale)
    p.save()
    if e.rotation:
        c = r.center()
        p.translate(c)
        p.rotate(e.rotation)
        p.translate(-c)
    if e.kind == "image" and e.image:
        img = image_of(e.image)
        if not img.isNull():
            p.drawImage(r, img)
    elif e.kind in ("rect", "ellipse", "rounded"):
        path = QPainterPath()
        if e.kind == "ellipse":
            path.addEllipse(r)
        elif e.kind == "rounded":
            rad = min(r.width(), r.height()) * 0.18
            path.addRoundedRect(r, rad, rad)
        else:
            path.addRect(r)
        if e.fill:
            p.fillPath(path, QColor(e.fill))
        if e.line and e.line_w > 0:
            p.setPen(QPen(QColor(e.line), max(1.0, e.line_w * scale)))
            p.drawPath(path)
        draw_text(p, e, r, scale)
    else:
        if e.fill:
            p.fillRect(r, QColor(e.fill))
        draw_text(p, e, r, scale)
    p.restore()


def draw_slide(p, deck, slide, target):
    """paint the whole slide into the rectangle target (keeps the slide's shape)"""
    scale = min(target.width() / deck.width, target.height() / deck.height)
    ox = target.x() + (target.width() - deck.width * scale) / 2
    oy = target.y() + (target.height() - deck.height * scale) / 2
    area = QRectF(ox, oy, deck.width * scale, deck.height * scale)
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    p.setRenderHint(QPainter.SmoothPixmapTransform)
    p.setRenderHint(QPainter.TextAntialiasing)
    p.setClipRect(area)
    p.fillRect(area, QColor(slide.background or "#FFFFFF"))
    if slide.bg_image:
        img = image_of(slide.bg_image)
        if not img.isNull():
            p.drawImage(area, img)
    for e in slide.elements:
        draw_element(p, e, scale, ox, oy)
    p.restore()
    return scale, ox, oy


def slide_image(deck, slide, width=320):
    h = int(width * deck.height / deck.width)
    img = QImage(width, h, QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.white)
    p = QPainter(img)
    draw_slide(p, deck, slide, QRectF(0, 0, width, h))
    p.end()
    return img


def export_pdf(deck, path):
    from PySide6.QtCore import QMarginsF, QSizeF
    from PySide6.QtGui import QPageLayout, QPageSize, QPdfWriter
    w = QPdfWriter(path)
    w.setResolution(144)
    short, long_ = sorted((deck.width, deck.height))
    size = QPageSize(QSizeF(short, long_), QPageSize.Point, "slide")     # Qt keeps page sizes upright ...
    w.setPageLayout(QPageLayout(size, QPageLayout.Landscape if deck.width > deck.height else QPageLayout.Portrait,
                                QMarginsF(0, 0, 0, 0)))                    # ... and the layout turns it
    p = QPainter(w)
    for i, s in enumerate(deck.slides):
        if i:
            w.newPage()
        draw_slide(p, deck, s, QRectF(0, 0, w.width(), w.height()))
    p.end()
