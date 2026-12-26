# v2 — real master (supersedes the 12-slide sample)

Built after internal review found v1 used blank layouts + text boxes and an Office-default theme. v2 is a real PowerPoint master:

- `master.pptx` / `master.potx` — 16:9, 16 named layouts callable from New Slide, 12 theme colors written into the theme (dk/lt/accent1-6/hlink/folHlink), every layout has title/body/footer/slide-number placeholders, 2 native editable charts with embedded workbooks, 1 native table, zero non-placeholder objects.
- `guide.pptx` — 5-page usage guide.
- `screenshots/` — one 1920x1080 render per layout; `overview.png` contact sheet.
- `validation-output.txt` — actual read-back validation output (layout/placeholder inventory, theme colors, file sizes, 165-placeholder edit roundtrip).
- `build_master.py` / `validate.py` — generator + validator, rerun to reproduce.

Fictional demo brand "Portico" member spaces. Final delivery adapts brand, colors, fonts and layout names to the brief.
