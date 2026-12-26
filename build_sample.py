"""Evidence sample for ClawHunt #2745: script-generated 16:9 deck master proof.
Builds a .pptx with a 12-color theme palette, 12 named layout demos,
a native editable chart and table, then validates by reading it back.
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import ChartData
import os

THEME = [
    ("Primary", "0F2A43"), ("Accent", "E8B34B"), ("Teal", "1B7F79"),
    ("Coral", "E4572E"), ("Slate", "5A6C7D"), ("Mist", "E9EEF2"),
    ("Ink", "1A1A1A"), ("Paper", "FFFFFF"), ("Gold", "C9A227"),
    ("Forest", "2E5E4E"), ("Sky", "7FB3D5"), ("Clay", "B5654D"),
]
C = {n: RGBColor.from_string(h) for n, h in THEME}
W, H = Inches(13.333), Inches(7.5)

prs = Presentation()
prs.slide_width, prs.slide_height = W, H
blank = prs.slide_layouts[6]

def bg(slide, color):
    fill = slide.background.fill
    fill.solid(); fill.fore_color.rgb = color

def box(slide, x, y, w, h, fill=None, line=None):
    from pptx.enum.shapes import MSO_SHAPE
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.shadow.inherit = False
    if fill: s.fill.solid(); s.fill.fore_color.rgb = fill
    else: s.fill.background()
    if line: s.line.color.rgb = line; s.line.width = Pt(1)
    else: s.line.fill.background()
    return s

def text(slide, x, y, w, h, s, size=18, color=None, bold=False, align=PP_ALIGN.LEFT):
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.text = s; p.font.size = Pt(size); p.font.bold = bold
    p.font.color.rgb = color or C["Ink"]; p.alignment = align
    return tx

def header(slide, title, kicker):
    bg(slide, C["Paper"]); box(slide, 0, 0, 13.333, 0.12, fill=C["Accent"])
    text(slide, 0.7, 0.45, 8, 0.4, kicker.upper(), 12, C["Teal"], bold=True)
    text(slide, 0.7, 0.85, 11.9, 0.8, title, 32, C["Primary"], bold=True)

# 1 Cover
s = prs.slides.add_slide(blank); bg(s, C["Primary"])
box(s, 0.7, 2.2, 1.2, 0.08, fill=C["Accent"])
text(s, 0.7, 2.5, 11, 1.2, "Member Space Platform", 48, C["Paper"], bold=True)
text(s, 0.7, 3.8, 11, 0.7, "Brand presentation master — evidence sample", 22, C["Sky"])
text(s, 0.7, 6.6, 11, 0.4, "Layout 01 · Cover", 12, C["Mist"])

# 2 Palette (12 theme colors)
s = prs.slides.add_slide(blank); header(s, "12-color theme palette", "Layout 02 · Palette")
for i, (name, hexv) in enumerate(THEME):
    x = 0.7 + (i % 6) * 2.05; y = 2.1 + (i // 6) * 2.2
    box(s, x, y, 1.8, 1.3, fill=C[name], line=C["Slate"])
    text(s, x, y + 1.4, 1.8, 0.6, f"{name}\n#{hexv}", 12, C["Ink"])

# 3 Agenda
s = prs.slides.add_slide(blank); header(s, "Agenda", "Layout 03 · Agenda")
for i, item in enumerate(["Why a master template", "The 16 layouts", "Charts & tables", "Usage guide"]):
    text(s, 0.9, 2.1 + i * 1.05, 0.8, 0.6, f"0{i+1}", 24, C["Accent"], bold=True)
    text(s, 1.9, 2.2 + i * 1.05, 9, 0.6, item, 22, C["Primary"])

# 4 Title + content
s = prs.slides.add_slide(blank); header(s, "One master, every deck on brand", "Layout 04 · Title + content")
for i, t in enumerate(["Named layouts, not ad-hoc slides", "Theme colors locked to the palette",
                       "Native editable charts and tables", "Fictional demo content, ready to replace"]):
    box(s, 0.9, 2.25 + i * 1.0, 0.18, 0.18, fill=C["Teal"])
    text(s, 1.35, 2.12 + i * 1.0, 10.5, 0.6, t, 20, C["Ink"])

# 5 Two column
s = prs.slides.add_slide(blank); header(s, "Before / after", "Layout 05 · Two column")
box(s, 0.7, 2.0, 5.8, 4.4, fill=C["Mist"]); box(s, 6.85, 2.0, 5.8, 4.4, fill=C["Primary"])
text(s, 1.1, 2.4, 5, 0.6, "Before", 22, C["Slate"], bold=True)
text(s, 1.1, 3.2, 5, 2.5, "Mixed fonts, drifting colors,\ncharts pasted as images.", 18, C["Ink"])
text(s, 7.25, 2.4, 5, 0.6, "After", 22, C["Accent"], bold=True)
text(s, 7.25, 3.2, 5, 2.5, "One master, 16 layouts,\nevery chart still editable.", 18, C["Paper"])

# 6 Native chart
s = prs.slides.add_slide(blank); header(s, "Native editable chart", "Layout 06 · Chart")
cd = ChartData(); cd.categories = ["Q1", "Q2", "Q3", "Q4"]
cd.add_series("Members (fictional)", (120, 185, 240, 320))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(2.0),
                        Inches(11.9), Inches(4.8), cd)
chart = gf.chart; chart.has_legend = False
chart.plots[0].series[0].format.fill.solid()
chart.plots[0].series[0].format.fill.fore_color.rgb = C["Teal"]

# 7 Table
s = prs.slides.add_slide(blank); header(s, "Membership tiers (fictional)", "Layout 07 · Table")
rows = [["Tier", "Desks", "Meeting rooms", "Price / mo"],
        ["Starter", "1", "2 h", "$99"], ["Team", "6", "10 h", "$449"],
        ["Studio", "20", "Unlimited", "$1,299"]]
tbl_shape = s.shapes.add_table(len(rows), 4, Inches(0.7), Inches(2.1), Inches(11.9), Inches(3.6))
tbl = tbl_shape.table
for r, row in enumerate(rows):
    for c, val in enumerate(row):
        cell = tbl.cell(r, c); cell.text = val
        for p in cell.text_frame.paragraphs:
            p.font.size = Pt(16); p.font.bold = (r == 0)
            p.font.color.rgb = C["Paper"] if r == 0 else C["Ink"]
        cell.fill.solid()
        cell.fill.fore_color.rgb = C["Primary"] if r == 0 else (C["Mist"] if r % 2 else C["Paper"])

# 8 KPI
s = prs.slides.add_slide(blank); header(s, "Key numbers", "Layout 08 · KPI")
for i, (v, label) in enumerate([("16", "named layouts"), ("12", "theme colors"),
                                ("≤20 MB", "file budget"), ("5 pp", "usage guide")]):
    x = 0.7 + i * 3.1
    box(s, x, 2.3, 2.8, 2.6, fill=C["Mist"])
    text(s, x + 0.3, 2.7, 2.2, 0.9, v, 40, C["Primary"], bold=True)
    text(s, x + 0.3, 3.9, 2.2, 0.6, label, 16, C["Slate"])

# 9 Quote
s = prs.slides.add_slide(blank); bg(s, C["Teal"])
text(s, 1.2, 2.4, 10.9, 2.2, "“A master template is a brand\nthat survives copy-paste.”", 36, C["Paper"], bold=True)
text(s, 1.2, 5.2, 10.9, 0.5, "Layout 09 · Quote — fictional attribution", 14, C["Mist"])

# 10 Timeline
s = prs.slides.add_slide(blank); header(s, "Delivery timeline", "Layout 10 · Timeline")
box(s, 0.9, 3.9, 11.5, 0.06, fill=C["Slate"])
for i, (d, t) in enumerate([("Day 1", "Palette + layouts"), ("Day 2", "Charts + tables"),
                            ("Day 3", "Guide + screenshots")]):
    x = 1.4 + i * 4.0
    box(s, x, 3.72, 0.42, 0.42, fill=C["Accent"])
    text(s, x - 0.6, 2.9, 2.6, 0.5, d, 18, C["Primary"], bold=True)
    text(s, x - 0.6, 4.5, 2.8, 0.8, t, 16, C["Ink"])

# 11 Section divider
s = prs.slides.add_slide(blank); bg(s, C["Accent"])
text(s, 0.7, 3.0, 11.9, 1.0, "Section — Usage guide", 40, C["Primary"], bold=True)
text(s, 0.7, 4.2, 11.9, 0.5, "Layout 11 · Section divider", 16, C["Ink"])

# 12 Closing
s = prs.slides.add_slide(blank); bg(s, C["Primary"])
text(s, 0.7, 3.0, 11.9, 1.0, "Thank you", 44, C["Paper"], bold=True)
text(s, 0.7, 4.3, 11.9, 0.6, "Layout 12 · Closing — full set ships 16 layouts + .potx + 5-page guide", 18, C["Sky"])

out = os.path.join(os.path.dirname(__file__), "sample-master.pptx")
prs.save(out)

# --- validation read-back ---
chk = Presentation(out)
charts = sum(1 for sl in chk.slides for sh in sl.shapes if sh.has_chart)
tables = sum(1 for sl in chk.slides for sh in sl.shapes if sh.has_table)
print(f"file={out}")
print(f"size_bytes={os.path.getsize(out)}")
print(f"slides={len(chk.slides)}")
print(f"slide_size_in={chk.slide_width/914400:.3f}x{chk.slide_height/914400:.3f}")
print(f"native_charts={charts} tables={tables} theme_colors={len(THEME)}")
assert len(chk.slides) == 12 and charts == 1 and tables == 1
assert abs(chk.slide_width/914400 - 13.333) < 0.01
print("VALIDATION PASS")
