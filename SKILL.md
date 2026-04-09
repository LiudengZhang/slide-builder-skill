# Slide Builder

## Overview

Build professional PPTX presentations programmatically using python-pptx. Generates clean, editable slides with a teal/dark color scheme, proper tables, styled bullet lists, and accent bars.

**Dependency:** `python-pptx` (`pip install python-pptx`)

## When to Use

- User asks to "make slides", "create a presentation", "build a deck", or "generate PPTX"
- User needs a quick slide deck for a meeting, presentation, or report
- User provides content and wants it formatted into slides

## Design System

### Color Palette

| Name | Hex | Use |
|------|-----|-----|
| TEAL | `#007C8A` | Accent bars, numbered bullets |
| DARK_TEAL | `#005F6B` | Titles, bold prefixes, tool names |
| WHITE | `#FFFFFF` | Title slide text, content slide backgrounds |
| LIGHT_GRAY | `#F0F0F0` | Subtle backgrounds |
| DARK_GRAY | `#333333` | Body text |
| MED_GRAY | `#666666` | Secondary text (journal names, captions) |
| TABLE_HEADER_BG | `#005F6B` | Table header row |
| TABLE_ALT_BG | `#E8F4F5` | Alternating table rows |
| ACCENT_ORANGE | `#E86C00` | Attribution highlights |

### Slide Dimensions

Widescreen: 13.333" x 7.5" (16:9)

### Font

Calibri throughout. Sizes:
- Slide title: 32pt bold
- Title slide heading: 40pt bold
- Body text: 18-22pt
- Table text: 14-16pt
- Captions/footers: 16-18pt

### Layout Patterns

**Title Slide:** Dark teal background, centered white text, thin white separator line, subtitle in lighter teal, footer details in muted teal.

**Content Slide:** White background, dark teal title at top, thin teal accent bar under title, content below.

**Table Slide:** White background, dark teal header row with white text, alternating white/light-teal rows, left-aligned text, bold first column.

**Bullet List Slide:** Bold prefix before colon in dark teal, rest in dark gray. Numbered lists use teal numbers.

## Skeleton Script

```python
"""Generate a PPTX presentation."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ── Color palette ──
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


def add_background(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 bold=False, color=DARK_GRAY, alignment=PP_ALIGN.LEFT):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = FONT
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
            run2.font.color.rgb = color
            run2.font.name = FONT
        else:
            run = p.add_run()
            run.text = item
            run.font.size = Pt(font_size)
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
    shape = slide.shapes.add_shape(1, Inches(0.8), top, Inches(11.7), height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = TEAL
    shape.line.fill.background()


# ── Build slides ──
# Title slide: add_background(slide, DARK_TEAL), centered white text
# Content slides: add_background(slide, WHITE), dark teal title + teal bar
# Tables: add_table with header row in TABLE_HEADER_BG, alternating rows
# See examples below for each pattern.
```

## Slide Type Examples

### Title Slide

```python
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_background(slide, DARK_TEAL)
add_text_box(slide, Inches(1), Inches(1.8), Inches(11.3), Inches(1.5),
             "Presentation Title", font_size=40, bold=True, color=WHITE,
             alignment=PP_ALIGN.CENTER)
# Separator line
line = slide.shapes.add_shape(1, Inches(4), Inches(3.4), Inches(5.3), Pt(2))
line.fill.solid()
line.fill.fore_color.rgb = WHITE
line.line.fill.background()
# Subtitle
add_text_box(slide, Inches(1), Inches(3.7), Inches(11.3), Inches(1),
             "Subtitle text here", font_size=24, color=RGBColor(0xB0, 0xDF, 0xE5),
             alignment=PP_ALIGN.CENTER)
```

### Content Slide with Bullets

```python
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, WHITE)
add_text_box(slide, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.8),
             "Slide Title", font_size=32, bold=True, color=DARK_TEAL)
add_teal_bar(slide, Inches(1.15))
items = ["Point 1: Description here", "Point 2: Another description"]
add_bullet_list(slide, Inches(1.2), Inches(1.6), Inches(10.5), Inches(4),
                items, font_size=22)
```

### Table Slide

```python
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, WHITE)
add_text_box(slide, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.8),
             "Table Title", font_size=32, bold=True, color=DARK_TEAL)
add_teal_bar(slide, Inches(1.15))

rows_data = [
    ("Column A", "Column B", "Column C"),  # header
    ("Row 1 A", "Row 1 B", "Row 1 C"),
    ("Row 2 A", "Row 2 B", "Row 2 C"),
]
col_widths = [Inches(3.2), Inches(5.5), Inches(3.0)]
table_shape = slide.shapes.add_table(len(rows_data), 3, Inches(0.8), Inches(1.5),
                                      sum(col_widths), Inches(len(rows_data) * 0.7))
table = table_shape.table
for ci, w in enumerate(col_widths):
    table.columns[ci].width = w
for ri, row in enumerate(rows_data):
    for ci, text in enumerate(row):
        cell = table.cell(ri, ci)
        if ri == 0:
            set_cell(cell, text, font_size=16, bold=True, color=WHITE,
                     bg=TABLE_HEADER_BG, alignment=PP_ALIGN.CENTER)
        else:
            bg = TABLE_ALT_BG if ri % 2 == 0 else TABLE_WHITE_BG
            set_cell(cell, text, font_size=14, bold=(ci == 0), bg=bg)
```

### Highlight Box

```python
box = slide.shapes.add_shape(1, Inches(1.0), Inches(4.0), Inches(11.3), Inches(2.2))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0xE8, 0xF4, 0xF5)
box.line.color.rgb = TEAL
box.line.width = Pt(1.5)
```

## Process

1. **Gather content** from the user — title, slides, bullet points, tables
2. **Write a Python script** using the skeleton and patterns above
3. **Run the script** to generate the PPTX
4. **Verify** the file was created and report the path

## Common Mistakes

| Mistake | Fix |
|---------|-----|
| Text overflows slide | Reduce font size or split across slides |
| Table too wide | Adjust col_widths to fit within 11.7" |
| Forgot word_wrap | Always set `tf.word_wrap = True` |
| Wrong layout index | Use `prs.slide_layouts[6]` (blank) for full control |
| File not found | Ensure python-pptx is installed: `pip install python-pptx` |
