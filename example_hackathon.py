"""Generate a 5-slide hackathon strategy PPTX presentation."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ── Color palette ──────────────────────────────────────────────
TEAL = RGBColor(0x00, 0x7C, 0x8A)
DARK_TEAL = RGBColor(0x00, 0x5F, 0x6B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF0, 0xF0, 0xF0)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)
MED_GRAY = RGBColor(0x66, 0x66, 0x66)
TABLE_HEADER_BG = RGBColor(0x00, 0x5F, 0x6B)
TABLE_ALT_BG = RGBColor(0xE8, 0xF4, 0xF5)
TABLE_WHITE_BG = RGBColor(0xFF, 0xFF, 0xFF)
ACCENT_ORANGE = RGBColor(0xE8, 0x6C, 0x00)

FONT = "Calibri"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

W = prs.slide_width
H = prs.slide_height


def add_background(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 bold=False, color=DARK_GRAY, alignment=PP_ALIGN.LEFT,
                 font_name=FONT):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return tf


def add_bullet_list(slide, left, top, width, height, items, font_size=18,
                    color=DARK_GRAY, bold_prefix=True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(8)
        p.level = 0
        # Split on first colon for bold prefix styling
        if bold_prefix and ": " in item:
            prefix, rest = item.split(": ", 1)
            run1 = p.add_run()
            run1.text = prefix + ": "
            run1.font.size = Pt(font_size)
            run1.font.bold = True
            run1.font.color.rgb = DARK_TEAL
            run1.font.name = FONT
            run2 = p.add_run()
            run2.text = rest
            run2.font.size = Pt(font_size)
            run2.font.bold = False
            run2.font.color.rgb = color
            run2.font.name = FONT
        else:
            run = p.add_run()
            run.text = item
            run.font.size = Pt(font_size)
            run.font.bold = False
            run.font.color.rgb = color
            run.font.name = FONT
    return tf


def set_cell(cell, text, font_size=14, bold=False, color=DARK_GRAY, bg=None,
             alignment=PP_ALIGN.LEFT):
    cell.text = ""
    p = cell.text_frame.paragraphs[0]
    p.alignment = alignment
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = FONT
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    if bg:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg


def add_teal_bar(slide, top, height=Inches(0.06)):
    """Add a thin teal accent bar."""
    shape = slide.shapes.add_shape(
        1,  # rectangle
        Inches(0.8), top, Inches(11.7), height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = TEAL
    shape.line.fill.background()


# ══════════════════════════════════════════════════════════════════
# SLIDE 1: Title
# ══════════════════════════════════════════════════════════════════
slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_background(slide1, DARK_TEAL)

add_text_box(slide1, Inches(1), Inches(1.8), Inches(11.3), Inches(1.5),
             "Hackathon Strategy: Decoding Functional Niches",
             font_size=40, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

# Thin white line separator
line = slide1.shapes.add_shape(1, Inches(4), Inches(3.4), Inches(5.3), Pt(2))
line.fill.solid()
line.fill.fore_color.rgb = WHITE
line.line.fill.background()

add_text_box(slide1, Inches(1), Inches(3.7), Inches(11.3), Inches(1),
             "Datasets D1 + D4 (discovery)  \u00b7  V1 (validation)",
             font_size=24, bold=False, color=RGBColor(0xB0, 0xDF, 0xE5),
             alignment=PP_ALIGN.CENTER)

add_text_box(slide1, Inches(1), Inches(5.2), Inches(11.3), Inches(0.8),
             "Colin Stroud Hackathon  |  April 30 \u2013 May 1, 2026  |  MD Anderson",
             font_size=18, bold=False, color=RGBColor(0x80, 0xC0, 0xCA),
             alignment=PP_ALIGN.CENTER)

add_text_box(slide1, Inches(1), Inches(5.8), Inches(11.3), Inches(0.6),
             "Organized by Linghua Wang",
             font_size=16, bold=False, color=RGBColor(0x80, 0xC0, 0xCA),
             alignment=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════
# SLIDE 2: Dataset Selection
# ══════════════════════════════════════════════════════════════════
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide2, WHITE)

add_text_box(slide2, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.8),
             "Dataset Selection", font_size=32, bold=True, color=DARK_TEAL)
add_teal_bar(slide2, Inches(1.15))

datasets = [
    "D1: Xenium, Protein panel, H&E",
    "D4: Xenium, Visium HD, Visium v2, scRNA, 5\u2019GEX, TCR VDJ, H&E",
    "V1 (validation): CosMx, CODEX",
]
add_bullet_list(slide2, Inches(1.2), Inches(1.6), Inches(10.5), Inches(2.5),
                datasets, font_size=22, bold_prefix=True)

# Highlight box
highlight_box = slide2.shapes.add_shape(
    1, Inches(1.0), Inches(4.0), Inches(11.3), Inches(2.2)
)
highlight_box.fill.solid()
highlight_box.fill.fore_color.rgb = RGBColor(0xE8, 0xF4, 0xF5)
highlight_box.line.color.rgb = TEAL
highlight_box.line.width = Pt(1.5)

highlights = [
    "D1 + D4 share Xenium + H&E \u2014 enables direct cross-dataset comparison",
    "D4 has immune profiling (5\u2019GEX + TCR VDJ) \u2014 critical for functional niche characterization",
    "V1 (CosMx + CODEX) provides cross-platform validation of discovered niches",
]
tf = add_text_box(slide2, Inches(1.4), Inches(4.15), Inches(10.5), Inches(2.0),
                  "Key Rationale", font_size=20, bold=True, color=DARK_TEAL)
for item in highlights:
    p = tf.add_paragraph()
    p.space_after = Pt(6)
    run = p.add_run()
    run.text = "\u2022  " + item
    run.font.size = Pt(17)
    run.font.color.rgb = DARK_GRAY
    run.font.name = FONT

# ══════════════════════════════════════════════════════════════════
# SLIDE 3: Analysis Pipeline (Table)
# ══════════════════════════════════════════════════════════════════
slide3 = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide3, WHITE)

add_text_box(slide3, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.8),
             "Analysis Pipeline", font_size=32, bold=True, color=DARK_TEAL)
add_teal_bar(slide3, Inches(1.15))

rows_data = [
    ("Task", "Question", "Tool"),
    ("1. Preprocessing", "QC, normalization, cell segmentation", "Squidpy + Scanpy"),
    ("2. Niche identification", "What are the spatial neighborhoods?", "CellCharter"),
    ("3. Niche communication", "What signaling drives each niche?", "NicheCompass"),
    ("4. Niche-specific programs", "Genes expressed because of niche context?", "Niche-DE"),
    ("5. Morphology mapping", "Do niches match tissue architecture?", "TESLA"),
    ("6. Cross-platform validation", "Do niches replicate on V1?", "CellCharter on CosMx"),
]

n_rows = len(rows_data)
n_cols = 3
col_widths = [Inches(3.2), Inches(5.5), Inches(3.0)]
table_width = sum(col_widths)
table_left = Inches(0.8)
table_top = Inches(1.5)
row_height = Inches(0.7)

table_shape = slide3.shapes.add_table(n_rows, n_cols, table_left, table_top,
                                       table_width, Inches(n_rows * 0.7))
table = table_shape.table

for ci, w in enumerate(col_widths):
    table.columns[ci].width = w

for ri, row in enumerate(rows_data):
    table.rows[ri].height = Emu(int(row_height))
    for ci, cell_text in enumerate(row):
        cell = table.cell(ri, ci)
        if ri == 0:
            set_cell(cell, cell_text, font_size=16, bold=True, color=WHITE,
                     bg=TABLE_HEADER_BG, alignment=PP_ALIGN.CENTER)
        else:
            bg = TABLE_ALT_BG if ri % 2 == 0 else TABLE_WHITE_BG
            set_cell(cell, cell_text, font_size=14, bold=(ci == 0),
                     color=DARK_GRAY, bg=bg)

# ══════════════════════════════════════════════════════════════════
# SLIDE 4: Expected Deliverable
# ══════════════════════════════════════════════════════════════════
slide4 = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide4, WHITE)

add_text_box(slide4, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.8),
             "Expected Discovery", font_size=32, bold=True, color=DARK_TEAL)
add_teal_bar(slide4, Inches(1.15))

deliverables = [
    "Identify functional niches in cancer tissue",
    "Map signaling programs driving each niche (NicheCompass)",
    "Find niche-context-dependent gene programs (Niche-DE)",
    "Link molecular niches to morphology (TESLA)",
    "Validate across platforms (V1: CosMx + CODEX)",
]

tf4 = add_text_box(slide4, Inches(1.2), Inches(1.8), Inches(10.5), Inches(0.5),
                   "", font_size=20)
for i, item in enumerate(deliverables):
    p = tf4.paragraphs[0] if i == 0 else tf4.add_paragraph()
    p.space_after = Pt(14)
    # Number bullet
    run_num = p.add_run()
    run_num.text = f"{i+1}.  "
    run_num.font.size = Pt(22)
    run_num.font.bold = True
    run_num.font.color.rgb = TEAL
    run_num.font.name = FONT
    # Text
    # Bold the parenthetical tool name
    if "(" in item:
        main, paren = item.split("(", 1)
        run_main = p.add_run()
        run_main.text = main.rstrip()
        run_main.font.size = Pt(20)
        run_main.font.color.rgb = DARK_GRAY
        run_main.font.name = FONT
        run_tool = p.add_run()
        run_tool.text = "  (" + paren
        run_tool.font.size = Pt(20)
        run_tool.font.bold = True
        run_tool.font.color.rgb = DARK_TEAL
        run_tool.font.name = FONT
    else:
        run_text = p.add_run()
        run_text.text = item
        run_text.font.size = Pt(20)
        run_text.font.color.rgb = DARK_GRAY
        run_text.font.name = FONT

# ══════════════════════════════════════════════════════════════════
# SLIDE 5: Key References
# ══════════════════════════════════════════════════════════════════
slide5 = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide5, WHITE)

add_text_box(slide5, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.8),
             "Key References", font_size=32, bold=True, color=DARK_TEAL)
add_teal_bar(slide5, Inches(1.15))

references = [
    ("CellCharter", "Nature Genetics, 2024", None),
    ("NicheCompass", "Nature Genetics, 2025", None),
    ("Niche-DE", "Genome Biology, 2024", None),
    ("TESLA", "Cell Systems, 2023", "Linghua Wang"),
    ("METI", "Nature Communications, 2024", "Linghua Wang"),
]

tf5 = add_text_box(slide5, Inches(1.2), Inches(1.8), Inches(10.5), Inches(0.5),
                   "", font_size=20)
for i, (name, journal, author) in enumerate(references):
    p = tf5.paragraphs[0] if i == 0 else tf5.add_paragraph()
    p.space_after = Pt(14)

    # Tool name (bold teal)
    run_name = p.add_run()
    run_name.text = name
    run_name.font.size = Pt(22)
    run_name.font.bold = True
    run_name.font.color.rgb = DARK_TEAL
    run_name.font.name = FONT

    # Journal (italic gray)
    run_journal = p.add_run()
    run_journal.text = f"  \u2014  {journal}"
    run_journal.font.size = Pt(20)
    run_journal.font.italic = True
    run_journal.font.color.rgb = MED_GRAY
    run_journal.font.name = FONT

    # Author note (orange accent)
    if author:
        run_author = p.add_run()
        run_author.text = f"  [{author}]"
        run_author.font.size = Pt(18)
        run_author.font.bold = True
        run_author.font.color.rgb = ACCENT_ORANGE
        run_author.font.name = FONT

# ── Save ───────────────────────────────────────────────────────
out = "/private/tmp/awesome-list-builder-skill/hackathon_pptx.pptx"
prs.save(out)
print(f"Saved: {out}")
