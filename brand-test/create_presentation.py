from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# Amazon Brand Colors
AMAZON_ORANGE = RGBColor(0xFF, 0x99, 0x00)
AMAZON_BLACK = RGBColor(0x23, 0x2F, 0x3E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
NEUTRAL_GRAY = RGBColor(0x6C, 0x75, 0x7D)
SUCCESS_GREEN = RGBColor(0x28, 0xA7, 0x45)

FONT_FAMILY = "Segoe UI"

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

def set_font(run, size_pt, bold=False, color=None, italic=False):
    run.font.name = FONT_FAMILY
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color

def add_rect(slide, left, top, width, height, fill_color=None, line_color=None):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text, size_pt, bold=False,
                color=None, align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_font(run, size_pt, bold=bold, color=color, italic=italic)
    return txBox

def add_logo_text(slide, left=0.3, top=0.15):
    """Add Amazon logo as styled text (amazon + orange smile underline symbol)."""
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(1.8), Inches(0.55)
    )
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "amazon"
    run.font.name = FONT_FAMILY
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.color.rgb = AMAZON_ORANGE

# ─── Slide 1: Title Slide ───────────────────────────────────────────────────

blank_layout = prs.slide_layouts[6]  # completely blank
slide1 = prs.slides.add_slide(blank_layout)

# Dark background
add_rect(slide1, 0, 0, 13.33, 7.5, fill_color=AMAZON_BLACK)

# Orange accent bar (top)
add_rect(slide1, 0, 0, 13.33, 0.08, fill_color=AMAZON_ORANGE)

# Orange accent bar (bottom)
add_rect(slide1, 0, 7.42, 13.33, 0.08, fill_color=AMAZON_ORANGE)

# Logo area top-left
add_logo_text(slide1, left=0.4, top=0.25)

# Amazon tagline small
add_textbox(slide1, 0.4, 0.75, 4, 0.3,
            "Work Hard. Have Fun. Make History.",
            8, color=NEUTRAL_GRAY, italic=True)

# Center divider line
add_rect(slide1, 2.5, 3.1, 8.33, 0.04, fill_color=AMAZON_ORANGE)

# Main title
add_textbox(slide1, 1.5, 1.5, 10.33, 1.2,
            "2048 Game", 44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_textbox(slide1, 1.5, 2.55, 10.33, 0.65,
            "Project Overview", 28, bold=False, color=AMAZON_ORANGE, align=PP_ALIGN.CENTER)

# Date
add_textbox(slide1, 1.5, 3.35, 10.33, 0.45,
            "July 19, 2026", 14, color=NEUTRAL_GRAY, align=PP_ALIGN.CENTER)

# Presenter line
add_textbox(slide1, 1.5, 3.85, 10.33, 0.4,
            "Amazon Engineering Team", 13, color=WHITE, align=PP_ALIGN.CENTER)

# Bottom tagline
add_textbox(slide1, 1.5, 6.8, 10.33, 0.45,
            "Delivering Innovation for Customers", 11,
            color=NEUTRAL_GRAY, align=PP_ALIGN.CENTER, italic=True)

# ─── Slide 2: Features ──────────────────────────────────────────────────────

slide2 = prs.slides.add_slide(blank_layout)

# White background
add_rect(slide2, 0, 0, 13.33, 7.5, fill_color=WHITE)

# Title bar (Amazon Black)
add_rect(slide2, 0, 0, 13.33, 1.2, fill_color=AMAZON_BLACK)

# Orange accent under title bar
add_rect(slide2, 0, 1.2, 13.33, 0.06, fill_color=AMAZON_ORANGE)

# Logo top-left in title bar
add_logo_text(slide2, left=0.35, top=0.2)

# Slide title
add_textbox(slide2, 0.5, 0.25, 12.33, 0.75,
            "Key Features", 28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Feature cards — 2×2 grid
features = [
    ("Score History", SUCCESS_GREEN,
     "Track every game's score with full\nhistorical records. Review past\nperformance and identify trends\nover time."),
    ("Leaderboard", AMAZON_ORANGE,
     "Competitive rankings that display\ntop scores across all players.\nReal-time updates keep standings\nalways current."),
    ("Game State Persistence", RGBColor(0x00, 0x73, 0xCF),
     "Save and resume gameplay at any\npoint. Browser storage ensures\nprogress is never lost between\nsessions."),
    ("React + TypeScript", AMAZON_BLACK,
     "Built on modern React with strict\nTypeScript. Component-driven\narchitecture delivers a fast,\nmaintainable codebase."),
]

card_positions = [
    (0.4, 1.45),
    (7.0, 1.45),
    (0.4, 4.1),
    (7.0, 4.1),
]

for (title, accent, body), (cx, cy) in zip(features, card_positions):
    # Card background
    card = add_rect(slide2, cx, cy, 5.9, 2.55, fill_color=RGBColor(0xF8, 0xF9, 0xFA))
    card.line.color.rgb = RGBColor(0xDE, 0xE2, 0xE6)
    card.line.width = Pt(1)

    # Accent left strip
    add_rect(slide2, cx, cy, 0.08, 2.55, fill_color=accent)

    # Feature title
    add_textbox(slide2, cx + 0.2, cy + 0.18, 5.5, 0.45,
                title, 15, bold=True, color=AMAZON_BLACK)

    # Body text
    add_textbox(slide2, cx + 0.2, cy + 0.65, 5.5, 1.75,
                body, 10.5, color=AMAZON_BLACK)

# Footer
add_rect(slide2, 0, 7.25, 13.33, 0.25, fill_color=AMAZON_BLACK)
add_textbox(slide2, 0.5, 7.27, 8, 0.2,
            "© 2026 Amazon.com, Inc. or its affiliates. All rights reserved.",
            7, color=NEUTRAL_GRAY)
add_textbox(slide2, 11.0, 7.27, 2, 0.2, "2", 8, color=NEUTRAL_GRAY, align=PP_ALIGN.RIGHT)

# ─── Slide 3: EPCC Workflow Summary ─────────────────────────────────────────

slide3 = prs.slides.add_slide(blank_layout)

add_rect(slide3, 0, 0, 13.33, 7.5, fill_color=WHITE)
add_rect(slide3, 0, 0, 13.33, 1.2, fill_color=AMAZON_BLACK)
add_rect(slide3, 0, 1.2, 13.33, 0.06, fill_color=AMAZON_ORANGE)

add_logo_text(slide3, left=0.35, top=0.2)

add_textbox(slide3, 0.5, 0.25, 12.33, 0.75,
            "EPCC Workflow — How We Built It", 28, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)

# Intro text
add_textbox(slide3, 0.5, 1.45, 12.33, 0.45,
            "We used Amazon's EPCC (Explore → Plan → Code → Commit) workflow to deliver a high-quality product.",
            11.5, color=AMAZON_BLACK)

# Phase boxes
phases = [
    ("E", "Explore", AMAZON_ORANGE,
     "Analyzed requirements, studied\nexisting 2048 implementations,\nand defined the feature scope\nand acceptance criteria."),
    ("P", "Plan", RGBColor(0x00, 0x73, 0xCF),
     "Designed component architecture,\nmapped data flows for score history\nand persistence, and created\nthe technical roadmap."),
    ("C", "Code", SUCCESS_GREEN,
     "Implemented React + TypeScript\ncomponents, custom hooks, game\nlogic, leaderboard, and storage\nlayer with full unit test coverage."),
    ("C", "Commit", AMAZON_BLACK,
     "Code reviewed, linted, type-\nchecked, and merged. Documentation\nupdated. Release packaged and\ndeployed to production."),
]

px_start = 0.4
py = 2.1
pw = 2.95
ph = 4.5

for i, (letter, phase_title, color, desc) in enumerate(phases):
    px = px_start + i * (pw + 0.15)

    # Phase card
    card = add_rect(slide3, px, py, pw, ph, fill_color=RGBColor(0xF8, 0xF9, 0xFA))
    card.line.color.rgb = RGBColor(0xDE, 0xE2, 0xE6)
    card.line.width = Pt(1)

    # Colored header band
    add_rect(slide3, px, py, pw, 0.85, fill_color=color)

    # Big letter
    add_textbox(slide3, px, py + 0.02, 0.9, 0.8,
                letter, 32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Phase name
    add_textbox(slide3, px + 0.85, py + 0.18, pw - 0.95, 0.55,
                phase_title, 15, bold=True, color=WHITE)

    # Description
    add_textbox(slide3, px + 0.12, py + 1.0, pw - 0.2, 3.3,
                desc, 10.5, color=AMAZON_BLACK)

# Arrow connectors (simple "→" text)
for i in range(3):
    arrow_x = px_start + (i + 1) * (pw + 0.15) - 0.22
    add_textbox(slide3, arrow_x, py + 1.7, 0.22, 0.45,
                "→", 18, bold=True, color=AMAZON_ORANGE, align=PP_ALIGN.CENTER)

# Closing tagline
add_textbox(slide3, 0.5, 6.75, 12.33, 0.45,
            "Work Hard. Have Fun. Make History.",
            11, bold=True, color=AMAZON_ORANGE, align=PP_ALIGN.CENTER, italic=True)

# Footer
add_rect(slide3, 0, 7.25, 13.33, 0.25, fill_color=AMAZON_BLACK)
add_textbox(slide3, 0.5, 7.27, 8, 0.2,
            "© 2026 Amazon.com, Inc. or its affiliates. All rights reserved.",
            7, color=NEUTRAL_GRAY)
add_textbox(slide3, 11.0, 7.27, 2, 0.2, "3", 8, color=NEUTRAL_GRAY, align=PP_ALIGN.RIGHT)

# ─── Save ────────────────────────────────────────────────────────────────────

output_path = "/workshop/brand-test/2048_Game_Project_Overview.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
