# CONTEXT – Digonto Slides

> Read this first. Status and open work: [PROJECT_NOTES.md](PROJECT_NOTES.md), [TODO.md](TODO.md).

## What it is
**Digonto Slides** – presentations that open and save PowerPoint (.pptx), with themes, layouts, PDF export and a
presenter view. One of the Digonto (দিগন্ত) programs by Razaur (GitHub org **digontodev**, digonto.dev).
AGPL-3.0-or-later, offline. DigontoOS, Ubuntu 24.04+ / Debian 13+, Windows 10/11 (x64 + ARM), macOS 11+.

## Tech
- Python 3.12 + PySide6 + python-pptx (lxml, Pillow, XlsxWriter). Entry point: `digonto_slides.py`.
- `slideskit/model.py` (Deck, Slide, Element in points, layouts, themes), `pptx_io.py` (open / save .pptx),
  `render.py` (QPainter drawing used by editor, thumbnails, show, PDF).
- Shared look: `digonto_frame.py`, `digonto_ui.py` (keep identical with the other apps).

## Rules
- Nothing is published without Razaur's OK; branch + pull request; release only when he asks.
