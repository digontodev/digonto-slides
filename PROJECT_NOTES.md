# Project notes – Digonto Slides

## Status
- 1.0.0 (22 Dec 2026): first version - layouts, themes, text / pictures / shapes, drag + resize + snapping, undo,
  notes, present + presenter view (second screen), .pptx open + save, PDF + PNG export.
- Test: `tests/test_slides.py` (all layouts -> .pptx -> back are identical, notes, colours, PDF pages) in the release
  workflow before the installers.

## Decisions
- .pptx is the file format (no own format): it works with everyone else's programs.
- Opening keeps the first font / size / colour of each text box (mixed formatting inside one box becomes one style).
