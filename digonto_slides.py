"""Digonto Slides - make presentations; opens and saves PowerPoint (.pptx), exports PDF, presents with a presenter
view on a second screen. Fully offline."""
try:
    from digonto_i18n import tr as _t
except ImportError:  # pragma: no cover
    def _t(s):
        return s

import json
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QPointF, QRectF, QSettings, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (QAction, QColor, QFont, QGuiApplication, QIcon, QImage, QKeySequence, QPainter, QPen,
                           QPixmap)
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QColorDialog, QComboBox, QDoubleSpinBox, QFileDialog,
                               QFontComboBox, QFormLayout, QHBoxLayout, QLabel, QListWidget, QListWidgetItem,
                               QMainWindow, QMenu, QMessageBox, QPlainTextEdit, QPushButton, QSplitter,
                               QStackedWidget, QToolButton, QVBoxLayout, QWidget)

import digonto_ui as ui
from slideskit import __version__ as VERSION
from slideskit import model, pptx_io, render

APP_NAME = "Digonto Slides"
SLUG = "digonto-slides"
LAYOUTS = ["Title", "Title and text", "Two columns", "Picture and text", "Big number", "Section", "Blank"]


def settings():
    return QSettings("Digonto", "Slides")


def png_bytes(img):
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    img.save(buf, "PNG")
    return bytes(ba)


def colour_icon(c, size=16):
    pm = QPixmap(size, size)
    pm.fill(QColor(c) if c else Qt.transparent)
    if not c:
        p = QPainter(pm)
        p.setPen(QPen(QColor("#FF6B6B"), 2))
        p.drawLine(0, size, size, 0)
        p.end()
    return QIcon(pm)


# ------------------------------------------------------------------------------------------------ canvas --
class Canvas(QWidget):
    """the slide you work on: click to choose, drag to move, the corners to resize, double-click to type"""
    changed = Signal()
    picked = Signal(object)

    def __init__(self, win):
        super().__init__()
        self.win = win
        self.sel = None
        self.drag = None              # ("move"|"tl"|"tr"|"bl"|"br", start point, start rect)
        self.guides = []
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setMinimumSize(400, 260)
        self.editor = QPlainTextEdit(self)
        self.editor.hide()
        self.editor.setStyleSheet("background: rgba(255,255,255,235); color: #111; border: 2px solid #D8456A;")
        self.editor.textChanged.connect(self._typed)
        self.editing = None

    @property
    def slide(self):
        return self.win.cur_slide()

    def geom(self):
        d = self.win.deck
        m = 24
        scale = min((self.width() - 2 * m) / d.width, (self.height() - 2 * m) / d.height)
        ox = (self.width() - d.width * scale) / 2
        oy = (self.height() - d.height * scale) / 2
        return scale, ox, oy

    def rect_of(self, e):
        s, ox, oy = self.geom()
        return QRectF(ox + e.x * s, oy + e.y * s, e.w * s, e.h * s)

    def paintEvent(self, _e):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(0, 0, 0, 60))
        sl = self.slide
        if sl is None:
            p.end()
            return
        s, ox, oy = self.geom()
        d = self.win.deck
        p.setPen(Qt.NoPen)
        p.fillRect(QRectF(ox + 4, oy + 6, d.width * s, d.height * s), QColor(0, 0, 0, 70))
        render.draw_slide(p, d, sl, QRectF(ox, oy, d.width * s, d.height * s))
        p.setRenderHint(QPainter.Antialiasing)
        for g in self.guides:
            p.setPen(QPen(QColor("#FF6F8E"), 1, Qt.DashLine))
            if g[0] == "v":
                p.drawLine(QPointF(ox + g[1] * s, oy), QPointF(ox + g[1] * s, oy + d.height * s))
            else:
                p.drawLine(QPointF(ox, oy + g[1] * s), QPointF(ox + d.width * s, oy + g[1] * s))
        if self.sel is not None and self.sel in sl.elements:
            r = self.rect_of(self.sel)
            p.setPen(QPen(QColor("#FF6F8E"), 1.5))
            p.setBrush(Qt.NoBrush)
            p.drawRect(r)
            p.setBrush(QColor("#FFFFFF"))
            for c in (r.topLeft(), r.topRight(), r.bottomLeft(), r.bottomRight()):
                p.drawEllipse(c, 5, 5)
        p.end()

    def _hit(self, pos):
        sl = self.slide
        if sl is None:
            return None, None
        if self.sel is not None and self.sel in sl.elements:
            r = self.rect_of(self.sel)
            for name, c in (("tl", r.topLeft()), ("tr", r.topRight()), ("bl", r.bottomLeft()),
                            ("br", r.bottomRight())):
                if (c - pos).manhattanLength() < 12:
                    return self.sel, name
        for e in reversed(sl.elements):
            if self.rect_of(e).contains(pos):
                return e, "move"
        return None, None

    def mousePressEvent(self, ev):
        self.finish_edit()
        e, part = self._hit(ev.position())
        self.sel = e
        self.picked.emit(e)
        if e is not None and ev.button() == Qt.LeftButton:
            self.drag = (part, ev.position(), QRectF(e.x, e.y, e.w, e.h))
            self.win.snap()
        self.update()

    def mouseMoveEvent(self, ev):
        if self.drag is None:
            e, part = self._hit(ev.position())
            self.setCursor({"tl": Qt.SizeFDiagCursor, "br": Qt.SizeFDiagCursor, "tr": Qt.SizeBDiagCursor,
                            "bl": Qt.SizeBDiagCursor, "move": Qt.SizeAllCursor}.get(part, Qt.ArrowCursor))
            return
        part, start, r0 = self.drag
        s, _ox, _oy = self.geom()
        dx = (ev.position().x() - start.x()) / s
        dy = (ev.position().y() - start.y()) / s
        e = self.sel
        d = self.win.deck
        self.guides = []
        if part == "move":
            x, y = r0.x() + dx, r0.y() + dy
            # snap to the middle and the edges of the slide
            for target, kind in ((d.width / 2 - e.w / 2, "vc"), (0, "vl"), (d.width - e.w, "vr")):
                if abs(x - target) < 6 / s:
                    x = target
                    self.guides.append(("v", target + (e.w / 2 if kind == "vc" else 0 if kind == "vl" else e.w)))
            for target, kind in ((d.height / 2 - e.h / 2, "hc"), (0, "ht"), (d.height - e.h, "hb")):
                if abs(y - target) < 6 / s:
                    y = target
                    self.guides.append(("h", target + (e.h / 2 if kind == "hc" else 0 if kind == "ht" else e.h)))
            e.x, e.y = x, y
        else:
            x0, y0, x1, y1 = r0.left(), r0.top(), r0.right(), r0.bottom()
            if "l" in part:
                x0 = min(x1 - 8, x0 + dx)
            if "r" in part:
                x1 = max(x0 + 8, x1 + dx)
            if "t" in part:
                y0 = min(y1 - 8, y0 + dy)
            if "b" in part:
                y1 = max(y0 + 8, y1 + dy)
            if e.kind == "image" and ev.modifiers() & Qt.ShiftModifier == 0:      # pictures keep their shape
                ar = r0.width() / max(r0.height(), 1)
                if "l" in part:
                    x0 = x1 - (y1 - y0) * ar
                else:
                    x1 = x0 + (y1 - y0) * ar
            e.x, e.y, e.w, e.h = x0, y0, x1 - x0, y1 - y0
        self.update()
        self.win.update_props()

    def mouseReleaseEvent(self, _ev):
        if self.drag is not None:
            self.drag = None
            self.guides = []
            self.update()
            self.changed.emit()

    def mouseDoubleClickEvent(self, ev):
        e, _part = self._hit(ev.position())
        if e is not None and e.kind != "image":
            self.start_edit(e)

    def start_edit(self, e):
        self.editing = e
        self.sel = e
        r = self.rect_of(e).toRect()
        self.editor.setGeometry(r.adjusted(-2, -2, 2, 2))
        f = render.font_for(e, self.geom()[0])
        self.editor.setFont(f)
        self.editor.blockSignals(True)
        self.editor.setPlainText(e.text)
        self.editor.blockSignals(False)
        self.editor.show()
        self.editor.setFocus()
        self.editor.selectAll()
        self.win.snap()

    def _typed(self):
        if self.editing is not None:
            self.editing.text = self.editor.toPlainText()
            self.win.thumb_later()

    def finish_edit(self):
        if self.editing is not None:
            self.editing = None
            self.editor.hide()
            self.changed.emit()
            self.setFocus()

    def keyPressEvent(self, ev):
        e = self.sel
        if e is None:
            return super().keyPressEvent(ev)
        step = 10 if ev.modifiers() & Qt.ShiftModifier else 1
        moves = {Qt.Key_Left: (-step, 0), Qt.Key_Right: (step, 0), Qt.Key_Up: (0, -step), Qt.Key_Down: (0, step)}
        if ev.key() in moves:
            self.win.snap()
            e.x += moves[ev.key()][0]
            e.y += moves[ev.key()][1]
            self.update()
            self.changed.emit()
        elif ev.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            self.win.delete_element()
        elif ev.key() in (Qt.Key_Return, Qt.Key_Enter, Qt.Key_F2) and e.kind != "image":
            self.start_edit(e)
        elif ev.key() == Qt.Key_Escape:
            self.sel = None
            self.picked.emit(None)
            self.update()
        else:
            super().keyPressEvent(ev)

    def resizeEvent(self, _e):
        if self.editing is not None:
            self.editor.setGeometry(self.rect_of(self.editing).toRect().adjusted(-2, -2, 2, 2))


# --------------------------------------------------------------------------------------------- presenting --
class Show(QWidget):
    """the slide full screen for the audience"""
    moved = Signal(int)

    def __init__(self, win, start):
        super().__init__()
        self.win = win
        self.i = start
        self.black = False
        self.setWindowTitle(_t("Presentation"))
        self.setStyleSheet("background: black;")
        self.setCursor(Qt.BlankCursor)

    def paintEvent(self, _e):
        p = QPainter(self)
        p.fillRect(self.rect(), Qt.black)
        if not self.black and 0 <= self.i < len(self.win.deck.slides):
            render.draw_slide(p, self.win.deck, self.win.deck.slides[self.i], QRectF(self.rect()))
        p.end()

    def go(self, i):
        n = len(self.win.deck.slides)
        if i >= n:
            self.close_all()
            return
        self.i = max(0, i)
        self.black = False
        self.update()
        self.moved.emit(self.i)

    def keyPressEvent(self, e):
        k = e.key()
        if k in (Qt.Key_Right, Qt.Key_Down, Qt.Key_Space, Qt.Key_PageDown, Qt.Key_Return, Qt.Key_N):
            self.go(self.i + 1)
        elif k in (Qt.Key_Left, Qt.Key_Up, Qt.Key_PageUp, Qt.Key_Backspace, Qt.Key_P):
            self.go(self.i - 1)
        elif k == Qt.Key_Home:
            self.go(0)
        elif k == Qt.Key_End:
            self.go(len(self.win.deck.slides) - 1)
        elif k in (Qt.Key_B, Qt.Key_Period):
            self.black = not self.black
            self.update()
        elif k in (Qt.Key_Escape, Qt.Key_Q):
            self.close_all()

    def mousePressEvent(self, e):
        self.go(self.i + (1 if e.button() == Qt.LeftButton else -1))

    def close_all(self):
        self.win.end_show()


class Presenter(QWidget):
    """the speaker's screen: this slide, the next one, the notes and a clock"""

    def __init__(self, win, show):
        super().__init__()
        self.win, self.show_w = win, show
        self.setWindowTitle(_t("Presenter view"))
        self.t0 = time.monotonic()
        g = QHBoxLayout(self)
        left = QVBoxLayout()
        self.now = QLabel()
        self.now.setMinimumSize(560, 315)
        self.now.setAlignment(Qt.AlignCenter)
        left.addWidget(self.now, 3)
        self.notes = QLabel()
        self.notes.setWordWrap(True)
        self.notes.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        self.notes.setStyleSheet("font-size: 20px;")
        left.addWidget(self.notes, 2)
        g.addLayout(left, 3)
        right = QVBoxLayout()
        self.clock = QLabel()
        self.clock.setStyleSheet("font-size: 34px; font-weight: 700;")
        right.addWidget(self.clock)
        self.count = QLabel()
        self.count.setStyleSheet("font-size: 18px;")
        right.addWidget(self.count)
        right.addWidget(QLabel(_t("Next:")))
        self.next = QLabel()
        self.next.setMinimumSize(300, 170)
        self.next.setAlignment(Qt.AlignTop)
        right.addWidget(self.next)
        row = QHBoxLayout()
        for text, d in (("◀ Back", -1), ("Next ▶", 1)):
            b = QPushButton(text)
            b.clicked.connect(lambda _c=False, dd=d: self.show_w.go(self.show_w.i + dd))
            row.addWidget(b)
        right.addLayout(row)
        end = QPushButton(_t("End the show"))
        end.clicked.connect(self.show_w.close_all)
        right.addWidget(end)
        right.addStretch(1)
        g.addLayout(right, 2)
        show.moved.connect(self.refresh)
        self.timer = QTimer(self, interval=500, timeout=self._tick)
        self.timer.start()
        self.refresh(show.i)

    def refresh(self, i):
        d = self.win.deck
        n = len(d.slides)
        if not (0 <= i < n):
            return
        self.now.setPixmap(QPixmap.fromImage(render.slide_image(d, d.slides[i], 900)).scaled(
            self.now.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))
        if i + 1 < n:
            self.next.setPixmap(QPixmap.fromImage(render.slide_image(d, d.slides[i + 1], 400)).scaled(
                self.next.width(), self.next.height(), Qt.KeepAspectRatio, Qt.SmoothTransformation))
        else:
            self.next.setText(_t("(end)"))
        self.notes.setText(d.slides[i].notes or "(no notes for this slide)")
        self.count.setText(f"Slide {i + 1} of {n}")

    def _tick(self):
        t = int(time.monotonic() - self.t0)
        self.clock.setText(f"{t // 60:02d}:{t % 60:02d}   ·   {time.strftime('%H:%M')}")

    def keyPressEvent(self, e):
        self.show_w.keyPressEvent(e)


# -------------------------------------------------------------------------------------------------- main --
class Main(QMainWindow):
    def __init__(self, path=None):
        super().__init__()
        self.icon = ui.app_icon(HERE, SLUG)
        self.setWindowIcon(self.icon)
        self.deck = model.Deck()
        self.path = None
        self.dirty = False
        self.undo_stack, self.redo_stack = [], []
        self.loading = False
        self.show_w = self.presenter = None
        self.thumb_timer = QTimer(self, singleShot=True, interval=250, timeout=self.refresh_thumbs)
        # slide list
        self.list = QListWidget()
        self.list.setViewMode(QListWidget.ListMode)
        self.list.setIconSize(QSize(176, 99))
        self.list.setDragDropMode(QAbstractItemView.InternalMove)
        self.list.setSpacing(4)
        self.list.setFixedWidth(220)
        self.list.currentRowChanged.connect(self._slide_picked)
        self.list.model().rowsMoved.connect(self._rows_moved)
        self.list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.list.customContextMenuRequested.connect(self._list_menu)
        # canvas + notes
        self.canvas = Canvas(self)
        self.canvas.changed.connect(self.edited)
        self.canvas.picked.connect(lambda _e: self.update_props())
        self.notes = QPlainTextEdit()
        self.notes.setPlaceholderText(_t("Speaker notes for this slide (only you see them while presenting)"))
        self.notes.setMaximumHeight(110)
        self.notes.textChanged.connect(self._notes_changed)
        mid = QWidget()
        mv = QVBoxLayout(mid)
        mv.setContentsMargins(0, 0, 0, 0)
        tools = QHBoxLayout()
        add = QToolButton()
        add.setText(_t("+ Slide"))
        add.setPopupMode(QToolButton.InstantPopup)
        am = QMenu(add)
        for lay in LAYOUTS:
            am.addAction(lay, lambda lay=lay: self.add_slide(lay))
        add.setMenu(am)
        tools.addWidget(add)
        for text, tip, fn in (("T  Text", "Add a text box", self.add_text), ("🖼  Picture", "Add a picture",
                                                                               self.add_picture)):
            b = QToolButton()
            b.setText(text)
            b.setToolTip(tip)
            b.clicked.connect(fn)
            tools.addWidget(b)
        shp = QToolButton()
        shp.setText(_t("◼  Shape"))
        shp.setPopupMode(QToolButton.InstantPopup)
        sm = QMenu(shp)
        for label, kind in (("Box", "rect"), ("Rounded box", "rounded"), ("Circle / ellipse", "ellipse")):
            sm.addAction(label, lambda k=kind: self.add_shape(k))
        shp.setMenu(sm)
        tools.addWidget(shp)
        th = QToolButton()
        th.setText(_t("🎨  Theme"))
        th.setPopupMode(QToolButton.InstantPopup)
        tm = QMenu(th)
        for name in model.THEMES:
            tm.addAction(colour_icon(model.THEMES[name][0]), name, lambda n=name: self.set_theme(n))
        th.setMenu(tm)
        tools.addWidget(th)
        tools.addStretch(1)
        pres = QPushButton(_t("▶  Present"))
        ui.primary(pres)
        pres.setToolTip(_t("Present from this slide (F5). With two screens the presenter view opens on yours."))
        pres.clicked.connect(lambda: self.present(self.list.currentRow()))
        tools.addWidget(pres)
        mv.addLayout(tools)
        mv.addWidget(self.canvas, 1)
        mv.addWidget(self.notes)
        # properties
        self.props = self._props_panel()
        body = QSplitter(Qt.Horizontal)
        lw = QWidget()
        lv = QVBoxLayout(lw)
        lv.setContentsMargins(8, 8, 0, 8)
        lv.addWidget(self.list)
        body.addWidget(lw)
        body.addWidget(mid)
        body.addWidget(self.props)
        body.setStretchFactor(1, 1)
        body.setSizes([230, 800, 280])
        central = QWidget()
        cl = QVBoxLayout(central)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(0)
        self.header = ui.make_header(APP_NAME, "Presentations - opens and saves PowerPoint", self.icon, self.about)
        cl.addWidget(self.header)
        cl.addWidget(body, 1)
        self.setCentralWidget(central)
        self.build_menu()
        self.resize(1320, 820)
        geo = settings().value("geometry")
        if geo:
            try:
                self.restoreGeometry(geo)
            except Exception:  # noqa: BLE001
                pass
        if path:
            self.open_path(path)
        else:
            self.new_deck()

    # ---- properties panel
    def _props_panel(self):
        w = QWidget()
        w.setMinimumWidth(260)
        v = QVBoxLayout(w)
        v.setContentsMargins(4, 8, 8, 8)
        self.prop_title = QLabel()
        self.prop_title.setStyleSheet("font-weight:700; font-size:14px;")
        v.addWidget(self.prop_title)
        self.pstack = QStackedWidget()
        # slide
        sp = QWidget()
        sf = QFormLayout(sp)
        self.bg_btn = QPushButton(_t("Colour …"))
        self.bg_btn.clicked.connect(self.pick_background)
        sf.addRow("Background", self.bg_btn)
        bgi = QPushButton(_t("Picture …"))
        bgi.clicked.connect(self.pick_bg_image)
        sf.addRow("", bgi)
        bgn = QPushButton(_t("No picture"))
        bgn.clicked.connect(self.clear_bg_image)
        sf.addRow("", bgn)
        self.size_cb = QComboBox()
        self.size_cb.addItems(list(model.SIZES))
        self.size_cb.activated.connect(self.set_size)
        sf.addRow("Slide size", self.size_cb)
        self.pstack.addWidget(sp)
        # element
        ep = QWidget()
        ef = QFormLayout(ep)
        self.f_font = QFontComboBox()
        self.f_font.currentFontChanged.connect(lambda f: self.set_prop("font", f.family()))
        ef.addRow("Font", self.f_font)
        self.f_size = QDoubleSpinBox()
        self.f_size.setRange(4, 400)
        self.f_size.setDecimals(1)
        self.f_size.valueChanged.connect(lambda v: self.set_prop("size", v))
        ef.addRow("Size", self.f_size)
        row = QHBoxLayout()
        self.f_bold = QToolButton()
        self.f_bold.setText("B")
        self.f_bold.setCheckable(True)
        self.f_bold.toggled.connect(lambda s: self.set_prop("bold", s))
        self.f_ital = QToolButton()
        self.f_ital.setText("I")
        self.f_ital.setCheckable(True)
        self.f_ital.toggled.connect(lambda s: self.set_prop("italic", s))
        row.addWidget(self.f_bold)
        row.addWidget(self.f_ital)
        self.align_btns = {}
        for a, t in (("left", "⟸"), ("center", "≡"), ("right", "⟹")):
            b = QToolButton()
            b.setText(t)
            b.setCheckable(True)
            b.setToolTip(a)
            b.clicked.connect(lambda _c=False, a=a: self.set_prop("align", a))
            self.align_btns[a] = b
            row.addWidget(b)
        row.addStretch(1)
        ef.addRow("", row)
        self.f_valign = QComboBox()
        self.f_valign.addItems(["top", "middle", "bottom"])
        self.f_valign.activated.connect(lambda _i: self.set_prop("valign", self.f_valign.currentText()))
        ef.addRow("Text at", self.f_valign)
        self.c_text = QPushButton(_t("Text colour …"))
        self.c_text.clicked.connect(lambda: self.pick_colour("color"))
        ef.addRow("", self.c_text)
        self.c_fill = QPushButton(_t("Fill …"))
        self.c_fill.clicked.connect(lambda: self.pick_colour("fill"))
        ef.addRow("", self.c_fill)
        self.c_line = QPushButton(_t("Line …"))
        self.c_line.clicked.connect(lambda: self.pick_colour("line"))
        ef.addRow("", self.c_line)
        self.f_linew = QDoubleSpinBox()
        self.f_linew.setRange(0, 40)
        self.f_linew.setDecimals(1)
        self.f_linew.valueChanged.connect(lambda v: self.set_prop("line_w", v))
        ef.addRow("Line width", self.f_linew)
        self.f_rot = QDoubleSpinBox()
        self.f_rot.setRange(-360, 360)
        self.f_rot.setDecimals(0)
        self.f_rot.setSuffix("°")
        self.f_rot.valueChanged.connect(lambda v: self.set_prop("rotation", v))
        ef.addRow("Turn", self.f_rot)
        self.geo = {}
        for k in ("x", "y", "w", "h"):
            sb = QDoubleSpinBox()
            sb.setRange(-5000, 5000)
            sb.setDecimals(0)
            sb.valueChanged.connect(lambda v, k=k: self.set_prop(k, v))
            self.geo[k] = sb
        gr = QHBoxLayout()
        for k in ("x", "y"):
            gr.addWidget(self.geo[k])
        ef.addRow("Place", gr)
        gr2 = QHBoxLayout()
        for k in ("w", "h"):
            gr2.addWidget(self.geo[k])
        ef.addRow("Size (pt)", gr2)
        for pair in ((("To front", self.to_front), ("To back", self.to_back)),
                     (("Copy", self.duplicate_element), ("Delete", self.delete_element))):
            ar = QHBoxLayout()
            for text, fn in pair:
                b = QPushButton(text)
                b.clicked.connect(fn)
                ar.addWidget(b)
            ef.addRow(ar)
        self.rep = QPushButton(_t("Replace picture …"))
        self.rep.clicked.connect(self.replace_picture)
        ef.addRow(self.rep)
        self.pstack.addWidget(ep)
        v.addWidget(self.pstack)
        v.addStretch(1)
        return w

    def update_props(self):
        if self.loading:
            return
        e = self.canvas.sel
        sl = self.cur_slide()
        self.loading = True
        if e is None or sl is None or e not in sl.elements:
            self.prop_title.setText(_t("Slide"))
            self.pstack.setCurrentIndex(0)
            self.bg_btn.setIcon(colour_icon(sl.background if sl else ""))
            self.size_cb.setCurrentText(next((k for k, v in model.SIZES.items()
                                              if abs(v[0] - self.deck.width) < 1 and abs(v[1] - self.deck.height) < 1),
                                             self.size_cb.currentText()))
        else:
            self.prop_title.setText({"text": "Text box", "image": "Picture", "rect": "Box", "rounded": "Rounded box",
                                     "ellipse": "Ellipse"}.get(e.kind, e.kind))
            self.pstack.setCurrentIndex(1)
            if e.font:
                self.f_font.setCurrentFont(QFont(e.font))
            self.f_size.setValue(e.size)
            self.f_bold.setChecked(e.bold)
            self.f_ital.setChecked(e.italic)
            for a, b in self.align_btns.items():
                b.setChecked(a == e.align)
            self.f_valign.setCurrentText(e.valign)
            self.c_text.setIcon(colour_icon(e.color))
            self.c_fill.setIcon(colour_icon(e.fill))
            self.c_line.setIcon(colour_icon(e.line))
            self.f_linew.setValue(e.line_w)
            self.f_rot.setValue(e.rotation)
            for k, sb in self.geo.items():
                sb.setValue(getattr(e, k))
            is_img = e.kind == "image"
            for wd in (self.f_font, self.f_size, self.f_bold, self.f_ital, self.f_valign, self.c_text,
                       *self.align_btns.values()):
                wd.setEnabled(not is_img)
            self.rep.setVisible(is_img)
        self.loading = False

    def set_prop(self, key, value):
        if self.loading:
            return
        e = self.canvas.sel
        if e is None:
            return
        self.snap(merge=key)
        setattr(e, key, value)
        if key == "align":
            for a, b in self.align_btns.items():
                b.setChecked(a == value)
        self.canvas.update()
        self.edited()

    def pick_colour(self, key):
        e = self.canvas.sel
        if e is None:
            return
        cur = getattr(e, key) or "#FFFFFF"
        m = QMenu(self)
        m.addAction(_t("No colour"), lambda: self.set_prop(key, ""))
        _b, title_c, text_c, accent, _f = self.deck.theme_colours()
        for c in (title_c, text_c, accent, "#FFFFFF", "#000000"):
            m.addAction(colour_icon(c), c, lambda c=c: self.set_prop(key, c))
        m.addAction(_t("Other colour …"), lambda: self._other_colour(key, cur))
        m.exec(self.cursor().pos())
        self.update_props()

    def _other_colour(self, key, cur):
        c = QColorDialog.getColor(QColor(cur), self, "Colour")
        if c.isValid():
            self.set_prop(key, c.name())

    # ---- menus
    def build_menu(self):
        mb = self.menuBar()

        def act(menu, text, fn, sc=None):
            a = QAction(text, self)
            if sc:
                a.setShortcut(QKeySequence(sc))
            a.triggered.connect(fn)
            menu.addAction(a)
            return a
        fm = mb.addMenu(_t("File"))
        act(fm, "New presentation", self.new_deck, "Ctrl+N")
        act(fm, "Open … (PowerPoint .pptx)", self.open_dialog, "Ctrl+O")
        act(fm, "Save", self.save, "Ctrl+S")
        act(fm, "Save as …", lambda: self.save(True), "Ctrl+Shift+S")
        fm.addSeparator()
        act(fm, "Export as PDF …", self.export_pdf, "Ctrl+E")
        act(fm, "Export slides as pictures (PNG) …", self.export_png)
        fm.addSeparator()
        act(fm, "Exit", self.close, "Ctrl+Q")
        em = mb.addMenu(_t("Edit"))
        act(em, "Undo", self.undo, "Ctrl+Z")
        act(em, "Redo", self.redo, "Ctrl+Y")
        em.addSeparator()
        act(em, "Copy this (duplicate)", self.duplicate_element, "Ctrl+D")
        act(em, "Delete", self.delete_element)
        em.addSeparator()
        act(em, "New slide", lambda: self.add_slide("Title and text"), "Ctrl+M")
        act(em, "Duplicate slide", self.duplicate_slide, "Ctrl+Shift+D")
        act(em, "Delete slide", self.delete_slide)
        im = mb.addMenu(_t("Insert"))
        act(im, "Text box", self.add_text, "Ctrl+Shift+T")
        act(im, "Picture …", self.add_picture, "Ctrl+Shift+P")
        act(im, "Box", lambda: self.add_shape("rect"))
        act(im, "Rounded box", lambda: self.add_shape("rounded"))
        act(im, "Circle / ellipse", lambda: self.add_shape("ellipse"))
        sm = mb.addMenu(_t("Present"))
        act(sm, "From the start", lambda: self.present(0), "F5")
        act(sm, "From this slide", lambda: self.present(self.list.currentRow()), "Shift+F5")
        ui.install_help_menu(self, APP_NAME, self.about)

    def about(self):
        html = ("<p>Make presentations with themes and layouts; open and save PowerPoint files (.pptx), export PDF "
                "and pictures, and present with a presenter view (notes, next slide, clock) on your screen while the "
                "audience sees the slide.</p><p>PowerPoint files are read and written with python-pptx (MIT).</p>")
        fr = getattr(ui, "_dg_frame", None)
        if fr is not None and hasattr(fr, "about_window"):
            fr.about_window(self, APP_NAME, VERSION, html, self.icon)
        else:
            QMessageBox.about(self, f"About {APP_NAME}", f"<h3>{APP_NAME} {VERSION}</h3>" + html)

    # ---- deck
    def cur_slide(self):
        i = self.list.currentRow()
        return self.deck.slides[i] if 0 <= i < len(self.deck.slides) else None

    def new_deck(self):
        if not self.maybe_save():
            return
        self.deck = model.Deck()
        self.deck.theme = "Clean White"
        self.deck.new_slide("Title")
        self.path = None
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.dirty = False
        self.fill_list(0)
        self.update_title()

    def open_dialog(self):
        if not self.maybe_save():
            return
        f, _ = QFileDialog.getOpenFileName(self, _t("Open presentation"), settings().value("dir", os.path.expanduser("~")),
                                           "PowerPoint (*.pptx)")
        if f:
            self.open_path(f)

    def open_path(self, path):
        try:
            deck = pptx_io.load(path)
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, APP_NAME, f"Could not open this file:\n{path}\n\n{e}")
            if not self.deck.slides:
                self.new_deck()
            return
        if not deck.slides:
            deck.new_slide("Title")
        self.deck = deck
        self.path = path
        settings().setValue("dir", os.path.dirname(path))
        try:
            ui.add_recent(SLUG, path)
        except Exception:  # noqa: BLE001
            pass
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.dirty = False
        self.fill_list(0)
        self.update_title()

    def save(self, as_new=False):
        self.canvas.finish_edit()
        path = self.path
        if as_new or not path:
            path, _ = QFileDialog.getSaveFileName(self, _t("Save presentation"),
                                                  path or os.path.join(settings().value("dir", os.path.expanduser("~")),
                                                                       "Presentation.pptx"), "PowerPoint (*.pptx)")
            if not path:
                return False
            if not path.lower().endswith(".pptx"):
                path += ".pptx"
        try:
            pptx_io.save(self.deck, path + ".part.pptx")
            os.replace(path + ".part.pptx", path)
        except Exception as e:  # noqa: BLE001
            QMessageBox.warning(self, APP_NAME, f"Could not save:\n{e}")
            return False
        self.path = path
        self.dirty = False
        settings().setValue("dir", os.path.dirname(path))
        self.update_title()
        return True

    def maybe_save(self):
        if not self.dirty:
            return True
        r = QMessageBox.question(self, APP_NAME, "Save the changes to this presentation?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            return self.save()
        return r == QMessageBox.Discard

    def export_pdf(self):
        self.canvas.finish_edit()
        base = os.path.splitext(self.path)[0] if self.path else os.path.join(os.path.expanduser("~"), "Presentation")
        f, _ = QFileDialog.getSaveFileName(self, _t("Export as PDF"), base + ".pdf", "PDF (*.pdf)")
        if f:
            render.export_pdf(self.deck, f)

    def export_png(self):
        d = QFileDialog.getExistingDirectory(self, _t("Folder for the pictures"), os.path.expanduser("~"))
        if not d:
            return
        for i, s in enumerate(self.deck.slides):
            render.slide_image(self.deck, s, 1920).save(os.path.join(d, f"Slide {i + 1:02d}.png"))

    def update_title(self):
        name = os.path.basename(self.path) if self.path else "New presentation"
        self.setWindowTitle(f"{'• ' if self.dirty else ''}{name} - {APP_NAME}")
        fr = getattr(self, "_dg_frame", None)
        if fr is not None and hasattr(fr, "set_subtitle"):
            fr.set_subtitle(("• " if self.dirty else "") + name)

    # ---- undo
    def snap(self, merge=None):
        """remember the deck before a change (several changes of the same field in a row = one undo step)"""
        key = (merge, id(self.canvas.sel)) if merge else None
        if key is not None and self.undo_stack and self.undo_stack[-1][0] == key and \
                time.monotonic() - self.undo_stack[-1][2] < 1.5:
            self.undo_stack[-1] = (key, self.undo_stack[-1][1], time.monotonic())
            return
        self.undo_stack.append((key, json.dumps(self.deck.snapshot()), time.monotonic()))
        del self.undo_stack[:-100]
        self.redo_stack.clear()

    def _restore(self, snap):
        row = self.list.currentRow()
        self.deck.restore(json.loads(snap))
        self.canvas.sel = None
        self.fill_list(min(row, len(self.deck.slides) - 1))
        self.edited(snap=False)

    def undo(self):
        if self.undo_stack:
            self.redo_stack.append(json.dumps(self.deck.snapshot()))
            self._restore(self.undo_stack.pop()[1])

    def redo(self):
        if self.redo_stack:
            self.undo_stack.append((None, json.dumps(self.deck.snapshot()), 0))
            self._restore(self.redo_stack.pop())

    def edited(self, snap=True):
        self.dirty = True
        self.update_title()
        self.thumb_later()
        self.update_props()

    # ---- slide list
    def fill_list(self, select=0):
        self.loading = True
        self.list.clear()
        for i, s in enumerate(self.deck.slides):
            it = QListWidgetItem(QIcon(QPixmap.fromImage(render.slide_image(self.deck, s, 352))), f"{i + 1}")
            self.list.addItem(it)
        self.loading = False
        self.list.setCurrentRow(max(0, min(select, self.list.count() - 1)))
        self._slide_picked(self.list.currentRow())

    def thumb_later(self):
        self.thumb_timer.start()
        self.canvas.update()

    def refresh_thumbs(self):
        for i, s in enumerate(self.deck.slides):
            it = self.list.item(i)
            if it is not None:
                it.setIcon(QIcon(QPixmap.fromImage(render.slide_image(self.deck, s, 352))))
                it.setText(str(i + 1))

    def _slide_picked(self, row):
        if self.loading:
            return
        self.canvas.finish_edit()
        self.canvas.sel = None
        s = self.cur_slide()
        self.notes.blockSignals(True)
        self.notes.setPlainText(s.notes if s else "")
        self.notes.blockSignals(False)
        self.canvas.update()
        self.update_props()

    def _rows_moved(self, *_):
        order = []
        ids = {}
        for s in self.deck.slides:
            ids[id(s)] = s
        # the list items know their old position by their text (1-based)
        old = list(self.deck.slides)
        for i in range(self.list.count()):
            order.append(old[int(self.list.item(i).text()) - 1])
        self.snap()
        self.deck.slides = order
        QTimer.singleShot(0, self.refresh_thumbs)
        self.edited()

    def _list_menu(self, pos):
        m = QMenu(self)
        sub = m.addMenu(_t("New slide"))
        for lay in LAYOUTS:
            sub.addAction(lay, lambda lay=lay: self.add_slide(lay))
        m.addAction(_t("Duplicate slide"), self.duplicate_slide)
        m.addAction(_t("Delete slide"), self.delete_slide)
        m.exec(self.list.mapToGlobal(pos))

    def _notes_changed(self):
        s = self.cur_slide()
        if s is not None and not self.loading:
            s.notes = self.notes.toPlainText()
            self.dirty = True
            self.update_title()

    def add_slide(self, layout):
        self.snap()
        at = self.list.currentRow() + 1
        if layout == "Blank":
            s = model.Slide()
            s.background = self.deck.theme_colours()[0]
            self.deck.slides.insert(at, s)
        else:
            self.deck.new_slide(layout, at)
        self.fill_list(at)
        self.edited()

    def duplicate_slide(self):
        s = self.cur_slide()
        if s is None:
            return
        self.snap()
        at = self.list.currentRow() + 1
        self.deck.slides.insert(at, s.copy())
        self.fill_list(at)
        self.edited()

    def delete_slide(self):
        if len(self.deck.slides) <= 1:
            return
        self.snap()
        i = self.list.currentRow()
        del self.deck.slides[i]
        self.fill_list(min(i, len(self.deck.slides) - 1))
        self.edited()

    # ---- elements
    def _add(self, e):
        s = self.cur_slide()
        if s is None:
            return
        self.snap()
        s.elements.append(e)
        self.canvas.sel = e
        self.canvas.setFocus()
        self.edited()

    def add_text(self):
        _bg, _t, text_c, _a, font = self.deck.theme_colours()
        W, H = self.deck.width, self.deck.height
        e = model.Element("text", W * 0.25, H * 0.4, W * 0.5, H * 0.14, text="Your text", size=H / 18,
                          color=text_c, font=font)
        self._add(e)
        self.canvas.start_edit(e)

    def add_shape(self, kind):
        accent = self.deck.theme_colours()[3]
        W, H = self.deck.width, self.deck.height
        self._add(model.Element(kind, W * 0.35, H * 0.3, W * 0.3, H * 0.3, fill=accent, color="#FFFFFF",
                                align="center", valign="middle", size=H / 20))

    def add_picture(self):
        f, _ = QFileDialog.getOpenFileName(self, _t("Picture"), settings().value("picdir", os.path.expanduser("~")),
                                           "Pictures (*.png *.jpg *.jpeg *.gif *.webp *.bmp *.svg)")
        if not f:
            return
        settings().setValue("picdir", os.path.dirname(f))
        data = self._picture_bytes(f)
        if not data:
            return
        img = QImage.fromData(data)
        W, H = self.deck.width, self.deck.height
        k = min(W * 0.6 / max(img.width(), 1), H * 0.6 / max(img.height(), 1))
        w, h = img.width() * k, img.height() * k
        self._add(model.Element("image", (W - w) / 2, (H - h) / 2, w, h, image=data))

    @staticmethod
    def _picture_bytes(path):
        if path.lower().endswith(".svg"):
            from PySide6.QtSvg import QSvgRenderer
            r = QSvgRenderer(path)
            if not r.isValid():
                return b""
            sz = r.defaultSize()
            k = 1600 / max(sz.width(), sz.height(), 1)
            img = QImage(int(sz.width() * k), int(sz.height() * k), QImage.Format_ARGB32_Premultiplied)
            img.fill(Qt.transparent)
            p = QPainter(img)
            r.render(p)
            p.end()
            return png_bytes(img)
        img = QImage(path)
        if img.isNull():
            return b""
        if max(img.width(), img.height()) > 2400:
            img = img.scaled(2400, 2400, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            return png_bytes(img)
        with open(path, "rb") as fh:
            return fh.read()

    def replace_picture(self):
        e = self.canvas.sel
        if e is None or e.kind != "image":
            return
        f, _ = QFileDialog.getOpenFileName(self, _t("Picture"), settings().value("picdir", os.path.expanduser("~")),
                                           "Pictures (*.png *.jpg *.jpeg *.gif *.webp *.bmp *.svg)")
        if f:
            data = self._picture_bytes(f)
            if data:
                self.snap()
                e.image = data
                self.edited()

    def delete_element(self):
        e, s = self.canvas.sel, self.cur_slide()
        if e is None or s is None or e not in s.elements:
            return
        self.snap()
        s.elements.remove(e)
        self.canvas.sel = None
        self.edited()

    def duplicate_element(self):
        e, s = self.canvas.sel, self.cur_slide()
        if e is None or s is None:
            return
        self.snap()
        c = e.copy()
        c.x += 16
        c.y += 16
        s.elements.append(c)
        self.canvas.sel = c
        self.edited()

    def to_front(self):
        e, s = self.canvas.sel, self.cur_slide()
        if e is not None and s is not None:
            self.snap()
            s.elements.remove(e)
            s.elements.append(e)
            self.edited()

    def to_back(self):
        e, s = self.canvas.sel, self.cur_slide()
        if e is not None and s is not None:
            self.snap()
            s.elements.remove(e)
            s.elements.insert(0, e)
            self.edited()

    # ---- slide look
    def pick_background(self):
        s = self.cur_slide()
        if s is None:
            return
        c = QColorDialog.getColor(QColor(s.background), self, "Background")
        if c.isValid():
            self.snap()
            s.background = c.name()
            self.edited()

    def pick_bg_image(self):
        s = self.cur_slide()
        f, _ = QFileDialog.getOpenFileName(self, _t("Background picture"), os.path.expanduser("~"),
                                           "Pictures (*.png *.jpg *.jpeg *.webp)")
        if f and s is not None:
            self.snap()
            s.bg_image = self._picture_bytes(f)
            self.edited()

    def clear_bg_image(self):
        s = self.cur_slide()
        if s is not None and s.bg_image:
            self.snap()
            s.bg_image = b""
            self.edited()

    def set_theme(self, name):
        self.snap()
        self.deck.apply_theme(name)
        self.fill_list(self.list.currentRow())
        self.edited()

    def set_size(self, _i):
        new = model.SIZES[self.size_cb.currentText()]
        if abs(new[0] - self.deck.width) < 1 and abs(new[1] - self.deck.height) < 1:
            return
        self.snap()
        kx, ky = new[0] / self.deck.width, new[1] / self.deck.height
        k = min(kx, ky)
        for s in self.deck.slides:
            for e in s.elements:
                e.x, e.w = e.x * kx, e.w * kx
                e.y, e.h = e.y * ky, e.h * ky
                e.size *= k
        self.deck.width, self.deck.height = new
        self.fill_list(self.list.currentRow())
        self.edited()

    # ---- present
    def present(self, start=0):
        if not self.deck.slides:
            return
        self.canvas.finish_edit()
        screens = QGuiApplication.screens()
        self.show_w = Show(self, max(0, start))
        target = screens[1] if len(screens) > 1 else self.screen()
        self.show_w.setGeometry(target.geometry())
        self.show_w.showFullScreen()
        self.show_w.activateWindow()
        if len(screens) > 1:                               # the speaker's screen: presenter view
            self.presenter = Presenter(self, self.show_w)
            self.presenter.setGeometry(self.screen().availableGeometry())
            self.presenter.showMaximized()

    def end_show(self):
        for w in (self.presenter, self.show_w):
            if w is not None:
                w.close()
                w.deleteLater()
        self.presenter = self.show_w = None
        self.activateWindow()

    def closeEvent(self, e):
        if not self.maybe_save():
            e.ignore()
            return
        settings().setValue("geometry", self.saveGeometry())
        super().closeEvent(e)


def main():
    if "--version" in sys.argv:
        print(VERSION)
        return
    ui.mac_app_name(APP_NAME)
    app = QApplication(sys.argv)
    if ui.forward_to_running(SLUG, sys.argv[1:]):
        os._exit(0)
    ui.setup_app(app, APP_NAME, SLUG, ui.app_icon(HERE, SLUG))
    path = next((a for a in sys.argv[1:] if os.path.isfile(a)), None)
    w = Main(path)
    w.show()
    extra = []

    def _open(p):
        x = Main(p)
        x.show()
        extra.append(x)
        return x
    ui.serve_single(SLUG, w, _open)
    rc = app.exec()
    os._exit(rc)


if __name__ == "__main__":
    main()
