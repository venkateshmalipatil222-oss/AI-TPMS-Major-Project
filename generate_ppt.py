"""
Generate a modern, presentation-ready 15-slide widescreen PowerPoint deck (.pptx)
for the AI-Powered Training & Placement Management System (AITPMS).
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

# ==============================================================================
# DESIGN SYSTEM & PALETTE
# ==============================================================================
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
TOTAL_SLIDES = 15

FONT_FAMILY = "Calibri"

# Colors
C_NAVY       = RGBColor(0x0F, 0x17, 0x2A)  # Dark hero / primary headings
C_NAVY_CARD  = RGBColor(0x1E, 0x29, 0x3B)  # Dark card on hero slides
C_SLATE_DARK = RGBColor(0x33, 0x41, 0x55)  # Strong body text
C_SLATE      = RGBColor(0x47, 0x55, 0x69)  # Regular body text
C_MUTED      = RGBColor(0x64, 0x74, 0x8B)  # Secondary / footer
C_BORDER     = RGBColor(0xE2, 0xE8, 0xF0)  # Subtle card border
C_BG_LIGHT   = RGBColor(0xF8, 0xFA, 0xFC)  # Clean slide canvas
C_BG_ALT     = RGBColor(0xF1, 0xF5, 0xF9)  # Alternating table / pill fill
C_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)

C_INDIGO     = RGBColor(0x4F, 0x46, 0xE5)  # Primary accent
C_INDIGO_DK  = RGBColor(0x37, 0x30, 0xA3)
C_INDIGO_LT  = RGBColor(0xEE, 0xF2, 0xFF)
C_INDIGO_BD  = RGBColor(0xC7, 0xD2, 0xFE)

C_CYAN       = RGBColor(0x02, 0x84, 0xC7)  # Secondary accent
C_CYAN_LT    = RGBColor(0xE0, 0xF2, 0xFE)
C_CYAN_BRT   = RGBColor(0x38, 0xBD, 0xF8)

C_EMERALD    = RGBColor(0x05, 0x96, 0x69)  # Success / AI accent
C_EMERALD_LT = RGBColor(0xEC, 0xFD, 0xF5)
C_EMERALD_BRT= RGBColor(0x34, 0xD3, 0x99)

C_AMBER      = RGBColor(0xD9, 0x77, 0x06)  # Highlight / Ethics / Caution
C_AMBER_LT   = RGBColor(0xFF, 0xFB, 0xEB)

C_ROSE       = RGBColor(0xE1, 0x1D, 0x48)  # Problem / Alert accent
C_ROSE_LT    = RGBColor(0xFF, 0xF1, 0xF2)

C_VIOLET     = RGBColor(0x7C, 0x3A, 0xED)
C_VIOLET_LT  = RGBColor(0xF5, 0xF3, 0xFF)


# ==============================================================================
# LOW-LEVEL HELPERS
# ==============================================================================
def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill=None, line=None, line_pt=1.0, rounded=False, radius=0.06):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line is not None:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_text(slide, x, y, w, h, text, size=12, bold=False, italic=False,
             color=C_SLATE_DARK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
             line_spacing=1.18):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.name = FONT_FAMILY
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


def add_bullets(slide, x, y, w, h, items, size=10.8, color=C_SLATE,
                bullet_color=C_INDIGO, space_after=5, line_spacing=1.16,
                bullet_char="▸ "):
    """
    items: list of strings OR list of (bold_prefix, rest_text) tuples.
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing

        r_b = p.add_run()
        r_b.text = bullet_char
        r_b.font.name = FONT_FAMILY
        r_b.font.size = Pt(size)
        r_b.font.bold = True
        r_b.font.color.rgb = bullet_color

        if isinstance(item, tuple):
            prefix, rest = item
            r_p = p.add_run()
            r_p.text = prefix
            r_p.font.name = FONT_FAMILY
            r_p.font.size = Pt(size)
            r_p.font.bold = True
            r_p.font.color.rgb = C_NAVY
            r_t = p.add_run()
            r_t.text = rest
            r_t.font.name = FONT_FAMILY
            r_t.font.size = Pt(size)
            r_t.font.color.rgb = color
        else:
            r_t = p.add_run()
            r_t.text = item
            r_t.font.name = FONT_FAMILY
            r_t.font.size = Pt(size)
            r_t.font.color.rgb = color
    return tb


def add_pill(slide, x, y, w, h, text, fill=C_INDIGO_LT, text_color=C_INDIGO_DK,
             line=None, size=9.0, bold=True):
    shp = add_rect(slide, x, y, w, h, fill=fill, line=line, line_pt=0.75, rounded=True, radius=0.45)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT_FAMILY
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = text_color
    return shp


def add_notes(slide, text):
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text


def add_chrome(slide, slide_num, eyebrow, title, subtitle=None):
    """Standard light-slide header + accent bar + subtle footer."""
    set_slide_bg(slide, C_BG_LIGHT)
    # Top slim accent bar
    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_INDIGO)
    add_rect(slide, 0, 0, 3.2, 0.08, fill=C_CYAN)

    # Eyebrow
    add_text(slide, 0.65, 0.30, 8.0, 0.28, eyebrow.upper(),
             size=9.5, bold=True, color=C_INDIGO)
    # Title
    add_text(slide, 0.65, 0.54, 12.0, 0.50, title,
             size=24.5, bold=True, color=C_NAVY)
    if subtitle:
        add_text(slide, 0.65, 1.03, 12.0, 0.34, subtitle,
                 size=11.5, color=C_MUTED)
        # subtle divider
        add_rect(slide, 0.65, 1.40, 12.03, 0.015, fill=C_BORDER)
    else:
        add_rect(slide, 0.65, 1.12, 12.03, 0.015, fill=C_BORDER)

    # Footer
    add_rect(slide, 0.65, 7.02, 12.03, 0.012, fill=C_BORDER)
    add_text(slide, 0.65, 7.08, 9.5, 0.28,
             "AITPMS  |  AI-Powered Training & Placement Management System",
             size=8.5, color=C_MUTED)
    add_text(slide, 11.4, 7.08, 1.28, 0.28,
             f"{slide_num} / {TOTAL_SLIDES}",
             size=8.5, bold=True, color=C_INDIGO, align=PP_ALIGN.RIGHT)


def style_cell(cell, text, size=9.8, bold=False, color=C_SLATE_DARK,
               fill=None, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE,
               pad_lr=0.10, pad_tb=0.06):
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = valign
    cell.margin_left = Inches(pad_lr)
    cell.margin_right = Inches(pad_lr)
    cell.margin_top = Inches(pad_tb)
    cell.margin_bottom = Inches(pad_tb)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.12
    r = p.add_run()
    r.text = text
    r.font.name = FONT_FAMILY
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color


def set_cell_borders(cell, border_color="E2E8F0", width="12700"):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        existing = tcPr.find(f"{{{tcPr.nsmap['a']}}}{tag.split(':')[1]}")
        if existing is not None:
            tcPr.remove(existing)
    for tag in ("lnL", "lnR", "lnT", "lnB"):
        ln = parse_xml(
            f'<a:{tag} {nsdecls("a")} w="{width}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{border_color}"/></a:solidFill>'
            f'</a:{tag}>'
        )
        tcPr.append(ln)


# ==============================================================================
# BUILD PRESENTATION
# ==============================================================================
def build_ppt(output_path: str):
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank = prs.slide_layouts[6]

    # ------------------------------------------------------------------
    # SLIDE 1: TITLE SLIDE (Dark Hero)
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, C_NAVY)

    # Decorative geometric accent shapes (clean right-side visual)
    add_rect(s1, 9.6, 0.0, 3.733, 7.5, fill=RGBColor(0x13, 0x1E, 0x35))
    add_rect(s1, 9.6, 0.0, 0.06, 7.5, fill=C_INDIGO)
    add_rect(s1, 0.0, 0.0, 9.6, 0.09, fill=C_CYAN_BRT)

    # Glowing subtle rings on right panel
    orb1 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.2), Inches(0.8), Inches(2.6), Inches(2.6))
    orb1.fill.solid(); orb1.fill.fore_color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    orb1.line.color.rgb = C_INDIGO; orb1.line.width = Pt(1.5)
    orb2 = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.85), Inches(4.55), Inches(2.0), Inches(2.0))
    orb2.fill.solid(); orb2.fill.fore_color.rgb = RGBColor(0x14, 0x2D, 0x3D)
    orb2.line.color.rgb = C_EMERALD_BRT; orb2.line.width = Pt(1.2)

    # Metric cards on right panel
    hero_stats = [
        ("29", "SQLAlchemy ORM\nRelational Models", C_CYAN_BRT, 1.35),
        ("59", "REST API Endpoints\nAcross 12 Modules", RGBColor(0xA5, 0xB4, 0xFC), 2.95),
        ("18", "Automated Pytest\nVerification Suites", C_EMERALD_BRT, 4.55),
    ]
    for val, lbl, accent, yy in hero_stats:
        add_rect(s1, 10.1, yy, 2.75, 1.25, fill=C_NAVY_CARD,
                 line=RGBColor(0x33, 0x41, 0x55), line_pt=1.0, rounded=True, radius=0.10)
        add_rect(s1, 10.1, yy, 0.09, 1.25, fill=accent, rounded=False)
        add_text(s1, 10.35, yy + 0.14, 2.3, 0.50, val, size=28, bold=True, color=accent)
        add_text(s1, 10.35, yy + 0.66, 2.3, 0.48, lbl, size=9.5, color=RGBColor(0xCB, 0xD5, 0xE1), line_spacing=1.12)

    # Eyebrow badge
    add_pill(s1, 0.80, 1.30, 3.35, 0.36, "ACADEMIC MAJOR PROJECT  •  2026",
             fill=RGBColor(0x1E, 0x29, 0x52), text_color=RGBColor(0xC7, 0xD2, 0xFE),
             line=C_INDIGO, size=9.0)

    # Main Title
    add_text(s1, 0.80, 1.90, 8.3, 1.65,
             "AI-Powered Training &\nPlacement Management\nSystem (AITPMS)",
             size=38, bold=True, color=C_WHITE, line_spacing=1.10)

    # Accent underline
    add_rect(s1, 0.80, 3.92, 1.85, 0.07, fill=C_CYAN_BRT)

    # Subtitle
    add_text(s1, 0.80, 4.18, 8.1, 0.85,
             "Intelligent Student Performance Tracking, Explainable Multi-Modal\n"
             "AI Mock Interviews, Resume Intelligence & Placement Support",
             size=15, color=RGBColor(0xCB, 0xD5, 0xE1), line_spacing=1.28)

    # Presenter / College metadata box
    add_rect(s1, 0.80, 5.45, 8.05, 1.25, fill=RGBColor(0x16, 0x22, 0x38),
             line=RGBColor(0x33, 0x41, 0x55), line_pt=0.9, rounded=True, radius=0.08)
    add_text(s1, 1.05, 5.62, 3.6, 0.28, "PRESENTED BY", size=8.5, bold=True, color=C_CYAN_BRT)
    add_text(s1, 1.05, 5.88, 3.7, 0.65, "[Your Name(s) / Team Members]\n[USN / Roll Number(s)]",
             size=10.5, color=RGBColor(0xE2, 0xE8, 0xF0), line_spacing=1.25)

    add_rect(s1, 4.85, 5.65, 0.015, 0.85, fill=RGBColor(0x33, 0x41, 0x55))
    add_text(s1, 5.10, 5.62, 3.5, 0.28, "GUIDE & DEPARTMENT", size=8.5, bold=True, color=C_EMERALD_BRT)
    add_text(s1, 5.10, 5.88, 3.5, 0.65, "[Guide Name, Designation]\n[Department & College Name]",
             size=10.5, color=RGBColor(0xE2, 0xE8, 0xF0), line_spacing=1.25)

    add_notes(s1, "Welcome everyone. Today I am presenting our major project: the AI-Powered Training & Placement Management System (AITPMS). It combines institutional placement management with explainable multi-modal AI—covering Resume Intelligence, NLP evaluation, Speech Fluency, and Computer Vision integrity monitoring—backed by 29 relational database models, 59 REST API endpoints, and 18 automated test suites.")

    # ------------------------------------------------------------------
    # SLIDE 2: PROBLEM STATEMENT
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    add_chrome(s2, 2, "01  •  Context & Motivation", "Problem Statement",
               "Key operational and preparation gaps in traditional campus placement workflows")

    problems = [
        ("01", "Fragmented Placement Operations", C_ROSE, C_ROSE_LT,
         "Colleges manage batches, attendance, mock tests, job drives, and round results across disconnected spreadsheets, emails, and messaging groups."),
        ("02", "Manual, Error-Prone Eligibility Checks", C_AMBER, C_AMBER_LT,
         "Screening hundreds of students against CGPA cutoffs, attendance minimums, active backlogs, branches, and required skills is slow and lacks auditability."),
        ("03", "Lack of Personalized Interview Feedback", C_INDIGO, C_INDIGO_LT,
         "Students rarely receive objective feedback on conceptual gaps, resume alignment, speaking pace (WPM), filler words, or structured STAR responses."),
        ("04", "Opaque & Unethical AI Tools", C_CYAN, C_CYAN_LT,
         "Many commercial AI tools act as black boxes, fail completely when offline or without GPUs, or make unscientific claims like emotion or deception detection."),
    ]
    coords = [(0.65, 1.75), (6.80, 1.75), (0.65, 3.90), (6.80, 3.90)]
    for (num, heading, accent, lt_fill, body), (cx, cy) in zip(problems, coords):
        add_rect(s2, cx, cy, 5.88, 1.90, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s2, cx, cy, 0.10, 1.90, fill=accent)
        add_pill(s2, cx + 0.30, cy + 0.28, 0.56, 0.34, num, fill=lt_fill, text_color=accent, size=10.5)
        add_text(s2, cx + 0.98, cy + 0.29, 4.65, 0.38, heading, size=13.5, bold=True, color=C_NAVY)
        add_text(s2, cx + 0.30, cy + 0.80, 5.28, 0.90, body, size=11.0, color=C_SLATE, line_spacing=1.28)

    # Bottom Impact Banner
    add_rect(s2, 0.65, 6.02, 12.03, 0.78, fill=C_NAVY, rounded=True, radius=0.08)
    add_text(s2, 0.95, 6.18, 1.9, 0.45, "CORE NEED  ▸", size=10.5, bold=True, color=C_CYAN_BRT, valign=MSO_ANCHOR.MIDDLE)
    add_text(s2, 2.55, 6.14, 9.85, 0.54,
             "A unified, transparent, and resilient platform that connects placement administration with explainable AI coaching and early intervention for trainers.",
             size=11.5, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE)

    add_notes(s2, "Highlight four real-world problems faced by colleges and students: fragmented Excel-based operations, slow manual eligibility checks, lack of actionable interview coaching, and black-box AI tools that claim pseudo-science or break offline.")

    # ------------------------------------------------------------------
    # SLIDE 3: OBJECTIVES
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    add_chrome(s3, 3, "02  •  Project Goals", "Objectives",
               "Six measurable engineering goals guiding AITPMS architecture and implementation")

    objectives = [
        ("01", "Unified Campus ERP", C_INDIGO,
         "Digitize courses, batches, attendance, mock tests, companies, job roles, and round tracking in one role-based web portal."),
        ("02", "Deterministic Eligibility", C_CYAN,
         "Automate student screening against CGPA, attendance %, branch, backlog, and skill rules with transparent pass/fail explanations."),
        ("03", "Resume Intelligence", C_EMERALD,
         "Extract text and sections from PDF resumes, map skills against a structured taxonomy, and perform job-specific ATS skill-gap analysis."),
        ("04", "Multi-Modal AI Interviews", C_VIOLET,
         "Conduct adaptive mock interviews integrating NLP answer scoring, speech fluency metrics (WPM & fillers), and CV integrity monitoring."),
        ("05", "Data-Driven Intervention", C_AMBER,
         "Identify weak domains (<65% benchmark) and attendance deficits (<75%) to generate prioritized training plans and PDF dossiers."),
        ("06", "Ethical & Resilient AI", C_ROSE,
         "Track observable physical signals only (no emotion/honesty claims) and enforce 3-tier fallbacks so the system never crashes offline."),
    ]
    grid = [
        (0.65, 1.78), (4.76, 1.78), (8.87, 1.78),
        (0.65, 4.30), (4.76, 4.30), (8.87, 4.30),
    ]
    for (num, heading, accent, body), (cx, cy) in zip(objectives, grid):
        add_rect(s3, cx, cy, 3.81, 2.22, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s3, cx, cy, 3.81, 0.08, fill=accent)
        # Circle badge
        circ = s3.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx + 0.25), Inches(cy + 0.26), Inches(0.54), Inches(0.54))
        circ.fill.solid(); circ.fill.fore_color.rgb = accent
        circ.line.fill.background()
        tf = circ.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = num; r.font.name = FONT_FAMILY; r.font.size = Pt(12)
        r.font.bold = True; r.font.color.rgb = C_WHITE

        add_text(s3, cx + 0.25, cy + 0.94, 3.30, 0.36, heading, size=13.5, bold=True, color=C_NAVY)
        add_text(s3, cx + 0.25, cy + 1.32, 3.30, 0.78, body, size=10.3, color=C_SLATE, line_spacing=1.22)

    add_notes(s3, "These six objectives map directly to our implemented modules. Emphasize explainability and zero-crash resilience—every AI subsystem has a deterministic fallback.")

    # ------------------------------------------------------------------
    # SLIDE 4: PROPOSED SOLUTION OVERVIEW
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    add_chrome(s4, 4, "03  •  System Overview", "Proposed Solution — AITPMS Platform",
               "Seven integrated subsystems forming a complete training-to-placement ecosystem")

    # Top row: 4 cards
    top_mods = [
        ("ERP & Drives", C_INDIGO, C_INDIGO_LT,
         ["Admin, Trainer & Student portals", "Courses, batches & attendance", "Companies, job roles & eligibility"]),
        ("Resume Intelligence", C_CYAN, C_CYAN_LT,
         ["PDF / text resume extraction", "Taxonomy skill recognition", "Student verification & ATS gap audit"]),
        ("3-Round Pipeline", C_EMERALD, C_EMERALD_LT,
         ["Round 1: Aptitude MCQ (>=65%)", "Round 2: Technical MCQ (>=70%)", "Round 3: AI Mock Interview"]),
        ("Adaptive AI Interview", C_VIOLET, C_VIOLET_LT,
         ["Resume-tailored questions", "Probing follow-up state machine", "NLP + Speech + Vision + Viva"]),
    ]
    for i, (mtitle, accent, lt_fill, pts) in enumerate(top_mods):
        cx = 0.65 + i * 3.06
        add_rect(s4, cx, 1.78, 2.86, 2.18, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_pill(s4, cx + 0.20, 1.98, 2.46, 0.36, mtitle, fill=lt_fill, text_color=accent, size=10.2)
        add_bullets(s4, cx + 0.20, 2.48, 2.46, 1.35, pts, size=10.0, bullet_color=accent, space_after=6)

    # Bottom row: 3 wider cards
    bot_mods = [
        ("AI Code Debugging Studio", C_AMBER, C_AMBER_LT,
         ["Curated real-world production bugs (mutable defaults, SQL injection, etc.) + AI-generated challenges.",
          "Line tagging, text/voice diagnosis input, evaluation & refactored solution feedback."]),
        ("AI Placement Mentor Chatbot", C_CYAN, C_CYAN_LT,
         ["Dual-engine support: Google Gemini LLM when configured + comprehensive offline placement knowledge base.",
          "Persistent per-student chat history covering registration, cutoffs, 3-round prep & stress protocols."]),
        ("Analytics & PDF Dossier", C_EMERALD, C_EMERALD_LT,
         ["Weighted performance tracking across attendance, aptitude, technical, communication & coding.",
          "Actionable recommendations for mentors and one-click institutional ReportLab PDF generation."]),
    ]
    for i, (mtitle, accent, lt_fill, pts) in enumerate(bot_mods):
        cx = 0.65 + i * 4.08
        add_rect(s4, cx, 4.20, 3.88, 2.02, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s4, cx, 4.20, 3.88, 0.08, fill=accent)
        add_text(s4, cx + 0.22, 4.40, 3.44, 0.34, mtitle, size=12.5, bold=True, color=C_NAVY)
        add_bullets(s4, cx + 0.22, 4.78, 3.44, 1.32, pts, size=9.8, bullet_color=accent, space_after=6)

    # Bottom pipeline ribbon
    add_rect(s4, 0.65, 6.40, 12.03, 0.44, fill=C_INDIGO_LT, line=C_INDIGO_BD, line_pt=0.8, rounded=True, radius=0.25)
    add_text(s4, 0.85, 6.44, 11.63, 0.36,
             "Core AI Philosophy:   Input   ➔   Explainable Processing   ➔   Observable Metrics   ➔   Database Persistence   ➔   Actionable UI & PDF",
             size=10.2, bold=True, color=C_INDIGO_DK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_notes(s4, "Walk through the 7 modules at a glance. Every AI feature follows a transparent pipeline from raw input to stored database result and actionable UI feedback.")

    # ------------------------------------------------------------------
    # SLIDE 5: USER ROLES & RBAC
    # ------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    add_chrome(s5, 5, "04  •  Access Control", "User Roles & Security Architecture",
               "Strict Role-Based Access Control (RBAC) enforcing least privilege across every endpoint")

    roles = [
        ("ADMIN", "Placement Director / Coordinator", C_INDIGO, C_INDIGO_LT, [
            "Manage courses, batches & enrollments",
            "Onboard companies & create job roles",
            "Configure CGPA, attendance & skill criteria",
            "Monitor institution-wide analytics dashboard",
            "Track placement rounds & drive outcomes",
            "Full oversight of audit logs & reports",
        ]),
        ("TRAINER", "Faculty / Placement Mentor", C_CYAN, C_CYAN_LT, [
            "Register & manage assigned training batches",
            "Mark daily attendance (present/absent/late)",
            "Create aptitude, technical MCQ & coding tests",
            "Review student scores & mock interview reports",
            "Identify flagged students (<60% overall score)",
            "Guide remediation via recommendation plans",
        ]),
        ("STUDENT", "Candidate / Job Seeker", C_EMERALD, C_EMERALD_LT, [
            "Maintain profile, CGPA, GitHub & LinkedIn links",
            "Upload PDF resume & verify extracted skills",
            "Check explainable eligibility & apply to drives",
            "Attempt timed tests & debugging challenges",
            "Take adaptive AI mock & viva interviews",
            "Chat with AI mentor & download PDF dossier",
        ]),
    ]
    for i, (badge, sub, accent, lt_fill, perms) in enumerate(roles):
        cx = 0.65 + i * 4.10
        add_rect(s5, cx, 1.78, 3.83, 4.12, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s5, cx, 1.78, 3.83, 0.92, fill=accent, rounded=False)
        add_text(s5, cx + 0.24, 1.92, 3.35, 0.34, badge, size=14, bold=True, color=C_WHITE)
        add_text(s5, cx + 0.24, 2.26, 3.35, 0.28, sub, size=9.8, color=RGBColor(0xE2, 0xE8, 0xF0))
        add_bullets(s5, cx + 0.24, 2.90, 3.35, 2.82, perms, size=10.3, bullet_color=accent, space_after=8, bullet_char="✔ ")

    # Security Strip
    add_rect(s5, 0.65, 6.12, 12.03, 0.72, fill=C_NAVY, rounded=True, radius=0.08)
    sec_items = [
        ("JWT HS256 Auth", "Stateless Bearer tokens (7-day expiry)"),
        ("Bcrypt Hashing", "Salted one-way password storage"),
        ("RBAC Dependencies", "Route-level role & ownership checks"),
        ("Safe File Uploads", "PDF/path sanitization & .env secrets"),
    ]
    for i, (st, sd) in enumerate(sec_items):
        sx = 0.90 + i * 2.94
        add_text(s5, sx, 6.23, 2.7, 0.24, f"●  {st}", size=9.8, bold=True, color=C_CYAN_BRT)
        add_text(s5, sx, 6.48, 2.7, 0.24, sd, size=8.6, color=RGBColor(0xCB, 0xD5, 0xE1))

    add_notes(s5, "Explain how the platform separates duties across Admin, Trainer, and Student. Highlight security: JWT Bearer auth, Bcrypt password hashing, ownership validation to prevent IDOR on interview sessions, and isolated .env secrets.")

    # ------------------------------------------------------------------
    # SLIDE 6: SYSTEM ARCHITECTURE
    # ------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    add_chrome(s6, 6, "05  •  Engineering Design", "System Architecture",
               "Clean 4-layer decoupled architecture supporting modular development and offline portability")

    layers = [
        ("LAYER 1", "Client Presentation\nLayer", C_INDIGO, C_INDIGO_LT, [
            ("Portals: ", "Admin, Trainer & Student responsive dashboards (HTML5, Tailwind CSS, Chart.js)"),
            ("Hardware APIs: ", "Web Speech API (STT/TTS) + Webcam Canvas Stream via getUserMedia"),
            ("API Client: ", "Centralized fetch wrapper with automatic JWT Bearer token injection"),
        ]),
        ("LAYER 2", "API Gateway &\nFastAPI Server", C_CYAN, C_CYAN_LT, [
            ("Framework: ", "FastAPI / Starlette / Uvicorn ASGI server on port 8080 with Swagger UI (/docs)"),
            ("Validation & Auth: ", "Pydantic v2 schemas, CORS middleware & JWT/RBAC route dependencies"),
            ("12 Route Modules (59 endpoints): ", "auth, student, academic, attendance, test, placement, resume, interview, analytics, report, chatbot, debugging"),
        ]),
        ("LAYER 3", "Business Logic &\nExplainable AI", C_EMERALD, C_EMERALD_LT, [
            ("Core Services: ", "Batches, Attendance stats, Timed tests, Deterministic Eligibility, ReportLab PDF"),
            ("AI Subsystems: ", "Resume Parser, NLP Evaluator (TF-IDF), Speech Fluency, YOLOv8n + MediaPipe Vision"),
            ("Smart Engines: ", "Adaptive Interview State Machine, Viva Defense, Debugging Studio, Mentor Chatbot"),
        ]),
        ("LAYER 4", "Persistence &\nStorage Layer", C_VIOLET, C_VIOLET_LT, [
            ("ORM: ", "SQLAlchemy 2.0 Declarative Mapped Models (29 normalized relational entities)"),
            ("Dual DB Engine: ", "MySQL 8.0+ (PyMySQL) with automatic zero-config SQLite3 fallback"),
            ("File Storage: ", "Structured uploads/ directory for candidate resumes, audio logs & PDF dossiers"),
        ]),
    ]
    for i, (tag, ltitle, accent, lt_fill, bullets) in enumerate(layers):
        ly = 1.66 + i * 1.32
        add_rect(s6, 0.65, ly, 12.03, 1.06, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s6, 0.65, ly, 2.65, 1.06, fill=accent, rounded=False)
        add_text(s6, 0.85, ly + 0.16, 2.25, 0.24, tag, size=8.5, bold=True, color=RGBColor(0xE2, 0xE8, 0xF0))
        add_text(s6, 0.85, ly + 0.38, 2.25, 0.56, ltitle, size=12.5, bold=True, color=C_WHITE, line_spacing=1.10)
        add_bullets(s6, 3.55, ly + 0.10, 8.95, 0.90, bullets, size=9.6, bullet_color=accent, space_after=3, line_spacing=1.12)

        if i < 3:
            # Connecting vertical arrow between layers
            arr = s6.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.50), Inches(ly + 1.07), Inches(0.32), Inches(0.24))
            arr.fill.solid(); arr.fill.fore_color.rgb = C_MUTED
            arr.line.fill.background()

    add_notes(s6, "This 4-layer architecture isolates UI, API validation, business/AI pipelines, and database persistence. SQLAlchemy lets the app switch seamlessly between MySQL 8+ for production and SQLite for zero-config local demos.")

    # ------------------------------------------------------------------
    # SLIDE 7: TECHNOLOGY STACK
    # ------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    add_chrome(s7, 7, "06  •  Tools & Libraries", "Technology Stack",
               "Modern, open-source Python and web ecosystem chosen for performance and explainability")

    rows = [
        ("Backend Framework", "Python 3.13, FastAPI, Uvicorn, Pydantic v2", "High-throughput async REST APIs & auto OpenAPI docs"),
        ("ORM & Database", "SQLAlchemy 2.0, MySQL 8.0+ (PyMySQL), SQLite3", "3NF relational storage with zero-config local fallback"),
        ("Auth & Security", "PyJWT (HS256), Bcrypt, FastAPI Depends RBAC", "Stateless authentication & role-protected routes"),
        ("NLP & LLM Engine", "Scikit-learn (TF-IDF, Cosine Similarity), Gemini API", "Explainable concept scoring + optional LLM probing"),
        ("Resume Parsing", "PyPDF, Regex Section & Taxonomy Matchers", "PDF text extraction & structured skill verification"),
        ("Computer Vision", "Ultralytics YOLOv8n, MediaPipe FaceMesh, OpenCV", "Person/device detection & 3D head pose (PnP solver)"),
        ("Speech & Voice", "Browser Web Speech API (STT/TTS), Wave Analyzer", "Live voice dictation, persona TTS, WPM & filler metrics"),
        ("PDF Reporting", "ReportLab PDF Engine", "Automated institutional student performance dossiers"),
        ("Frontend UI", "HTML5, Tailwind CSS, JavaScript, Chart.js, Lucide", "Responsive dashboard, charts & webcam integration"),
        ("Automated Testing", "Pytest, HTTPX TestClient", "18 automated test modules across core & AI workflows"),
    ]
    tbl_shape = s7.shapes.add_table(len(rows) + 1, 3, Inches(0.65), Inches(1.68), Inches(12.03), Inches(5.10))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(2.55)
    tbl.columns[1].width = Inches(4.85)
    tbl.columns[2].width = Inches(4.63)

    headers = ["Layer / Domain", "Technologies & Libraries", "Primary Role in AITPMS"]
    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        style_cell(cell, h, size=10.5, bold=True, color=C_WHITE, fill=C_NAVY, pad_tb=0.09)
        set_cell_borders(cell, "0F172A")

    for r_idx, (layer, tech, role) in enumerate(rows, start=1):
        bg = C_WHITE if r_idx % 2 == 1 else C_BG_ALT
        c0, c1, c2 = tbl.cell(r_idx, 0), tbl.cell(r_idx, 1), tbl.cell(r_idx, 2)
        style_cell(c0, layer, size=9.8, bold=True, color=C_INDIGO_DK, fill=bg)
        style_cell(c1, tech, size=9.6, color=C_NAVY, fill=bg)
        style_cell(c2, role, size=9.6, color=C_SLATE, fill=bg)
        for c in (c0, c1, c2):
            set_cell_borders(c, "E2E8F0")

    add_notes(s7, "Briefly mention why each choice was made: FastAPI for automatic docs and Pydantic validation, SQLAlchemy for MySQL/SQLite portability, Scikit-learn/TF-IDF for explainable local scoring, YOLOv8n + MediaPipe for real-time vision, and ReportLab for PDF dossiers.")

    # ------------------------------------------------------------------
    # SLIDE 8: CORE ACADEMIC & PLACEMENT MODULES
    # ------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    add_chrome(s8, 8, "07  •  Core ERP Modules", "Academic, Assessment & Placement Management",
               "End-to-end operational backbone powering training batches and corporate drives")

    erp_cards = [
        ("Academic & Batch Management", C_INDIGO, C_INDIGO_LT, [
            "Course catalog & batch creation with trainer mapping",
            "Enrollment management (batch_students join table)",
            "Endpoints: /academic/courses, /batches, /enroll",
        ]),
        ("Attendance & Compliance", C_CYAN, C_CYAN_LT, [
            "Tracks present, absent, late & excused statuses",
            "Real-time per-student attendance % calculation",
            "Flags attendance <75% for mandatory remediation",
        ]),
        ("Assessments & Mock Tests", C_EMERALD, C_EMERALD_LT, [
            "Supports Aptitude, Technical MCQ, Coding & Custom",
            "Timed tests with instant grading & answer breakdown",
            "Feeds scores directly into analytics & recommendations",
        ]),
        ("Companies, Drives & Rounds", C_VIOLET, C_VIOLET_LT, [
            "Stores company profiles, job roles & salary (LPA)",
            "Job requirements: min CGPA, attendance, skills, backlogs",
            "Sequential round workflow tracking & reset support",
        ]),
    ]
    ec = [(0.65, 1.72), (6.80, 1.72), (0.65, 3.64), (6.80, 3.64)]
    for (ct, accent, lt_fill, pts), (cx, cy) in zip(erp_cards, ec):
        add_rect(s8, cx, cy, 5.88, 1.70, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s8, cx, cy, 0.10, 1.70, fill=accent)
        add_text(s8, cx + 0.28, cy + 0.20, 5.3, 0.34, ct, size=13.0, bold=True, color=C_NAVY)
        add_bullets(s8, cx + 0.28, cy + 0.60, 5.3, 0.98, pts, size=10.2, bullet_color=accent, space_after=5)

    # Bottom: Deterministic Eligibility Engine bar
    add_rect(s8, 0.65, 5.58, 12.03, 1.24, fill=C_INDIGO_LT, line=C_INDIGO_BD, line_pt=1.0, rounded=True, radius=0.08)
    add_text(s8, 0.92, 5.70, 11.4, 0.28,
             "DETERMINISTIC PLACEMENT ELIGIBILITY ENGINE   (/api/v1/placement/jobs/{job_id}/check-eligibility/{student_id})",
             size=9.5, bold=True, color=C_INDIGO_DK)

    gates = ["CGPA >= Cutoff", "Attendance >= Min %", "Branch Eligible", "Backlogs <= Max", "Resume Skills Match"]
    for i, g in enumerate(gates):
        gx = 0.92 + i * 2.02
        add_pill(s8, gx, 6.08, 1.80, 0.48, g, fill=C_WHITE, text_color=C_NAVY, line=C_INDIGO_BD, size=9.2)
        if i < 4:
            add_text(s8, gx + 1.80, 6.13, 0.22, 0.36, "+", size=12, bold=True, color=C_INDIGO, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_pill(s8, 11.02, 6.06, 1.42, 0.52, "PASS / FAIL\n+ Reasons", fill=C_EMERALD, text_color=C_WHITE, size=8.6)

    add_notes(s8, "Stress that eligibility screening is 100% deterministic and auditable—no black-box AI rejects a student. Every failed criterion is returned explicitly to both student and trainer.")

    # ------------------------------------------------------------------
    # SLIDE 9: RESUME INTELLIGENCE & SKILL-GAP ANALYSIS
    # ------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    add_chrome(s9, 9, "08  •  Resume Intelligence", "Resume Parsing & ATS Skill-Gap Analysis",
               "Transforming unstructured PDF resumes into verified candidate skill profiles")

    steps = [
        ("1", "PDF / Text\nUpload", "Candidate uploads\nPDF or pastes text", C_INDIGO),
        ("2", "Text\nExtraction", "pypdf extracts &\ncleans Unicode text", C_CYAN),
        ("3", "Section\nClassification", "Detects Education,\nSkills & Projects", C_VIOLET),
        ("4", "Taxonomy\nSkill Match", "Maps languages,\nDBs, Cloud & tools", C_EMERALD),
        ("5", "Verify &\nGap Audit", "Student confirms;\nATS matches JD", C_AMBER),
    ]
    for i, (num, st, sd, accent) in enumerate(steps):
        sx = 0.65 + i * 2.48
        add_rect(s9, sx, 1.82, 2.12, 2.10, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.08)
        add_rect(s9, sx, 1.82, 2.12, 0.10, fill=accent)
        circ = s9.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx + 0.80), Inches(2.08), Inches(0.52), Inches(0.52))
        circ.fill.solid(); circ.fill.fore_color.rgb = accent; circ.line.fill.background()
        tf = circ.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = num; r.font.name = FONT_FAMILY; r.font.size = Pt(12); r.font.bold = True; r.font.color.rgb = C_WHITE

        add_text(s9, sx + 0.12, 2.70, 1.88, 0.56, st, size=12.0, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, line_spacing=1.1)
        add_text(s9, sx + 0.12, 3.30, 1.88, 0.50, sd, size=9.4, color=C_MUTED, align=PP_ALIGN.CENTER, line_spacing=1.15)
        if i < 4:
            arr = s9.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(sx + 2.15), Inches(2.74), Inches(0.30), Inches(0.28))
            arr.fill.solid(); arr.fill.fore_color.rgb = C_INDIGO
            arr.line.fill.background()

    # Two lower detail cards
    add_rect(s9, 0.65, 4.22, 5.88, 2.52, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s9, 0.92, 4.42, 5.3, 0.34, "Skill Taxonomy Categories Extracted", size=12.5, bold=True, color=C_NAVY)
    add_bullets(s9, 0.92, 4.82, 5.3, 1.78, [
        ("Languages: ", "Python, Java, C++, JavaScript, TypeScript, SQL"),
        ("Frameworks: ", "FastAPI, Django, React, Express, PyTorch"),
        ("Databases & Cloud: ", "MySQL, PostgreSQL, MongoDB, Docker, AWS"),
        ("Tools & Practices: ", "Git, CI/CD, Agile, REST APIs"),
    ], size=10.3, bullet_color=C_CYAN, space_after=8)

    add_rect(s9, 6.80, 4.22, 5.88, 2.52, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s9, 7.07, 4.42, 5.3, 0.34, "Key Resume Endpoints & Value", size=12.5, bold=True, color=C_NAVY)
    add_bullets(s9, 7.07, 4.82, 5.3, 1.78, [
        ("/resume/upload & /upload-file: ", "SHA-256 hash stored with active version flag"),
        ("/resume/analyze-gap: ", "Compares candidate skills vs. target job role"),
        ("/resume/audit: ", "ATS readiness feedback & missing keywords"),
        ("Interview Link: ", "Extracted skills automatically drive tailored mock questions"),
    ], size=10.3, bullet_color=C_EMERALD, space_after=8)

    add_notes(s9, "Walk through the 5-step pipeline from PDF upload to ATS skill-gap audit. Emphasize that students can verify extracted skills before saving, and those exact skills feed directly into the AI Mock Interview question generator.")

    # ------------------------------------------------------------------
    # SLIDE 10: ADAPTIVE AI MOCK INTERVIEW ENGINE
    # ------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    add_chrome(s10, 10, "09  •  Adaptive AI Interviews", "Adaptive AI Mock Interview & Viva Engine",
               "Deterministic multi-turn state machine with dynamic probing, personas & project defense")

    # State machine flow
    add_rect(s10, 0.65, 1.70, 12.03, 1.38, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s10, 0.90, 1.82, 8.5, 0.26, "ADAPTIVE INTERVIEW STATE MACHINE   (backend/app/ai/interview/state_machine.py)",
             size=9.0, bold=True, color=C_INDIGO)

    states = [
        ("INITIALIZED", C_SLATE),
        ("QUESTION_ACTIVE", C_INDIGO),
        ("ANSWER_EVALUATED", C_CYAN),
        ("FOLLOW_UP_PROBING", C_AMBER),
        ("COMPLETED", C_EMERALD),
    ]
    for i, (st, sc) in enumerate(states):
        sx = 0.90 + i * 2.34
        add_pill(s10, sx, 2.26, 2.02, 0.52, st, fill=sc, text_color=C_WHITE, size=8.8)
        if i < 4:
            arr = s10.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(sx + 2.05), Inches(2.40), Inches(0.25), Inches(0.22))
            arr.fill.solid(); arr.fill.fore_color.rgb = C_MUTED; arr.line.fill.background()

    # Left: Features & Probing logic
    add_rect(s10, 0.65, 3.30, 6.20, 3.45, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s10, 0.65, 3.30, 6.20, 0.08, fill=C_INDIGO)
    add_text(s10, 0.92, 3.52, 5.7, 0.34, "Core Adaptive Capabilities", size=13.0, bold=True, color=C_NAVY)
    add_bullets(s10, 0.92, 3.96, 5.7, 2.60, [
        ("Resume-Tailored Queue: ", "Generates questions from candidate skills and target role."),
        ("Zero-Repetition Tracking: ", "Maintains asked_question_texts set per session."),
        ("Gap-Driven Follow-Ups: ", "Detects missing concepts and probes deeper dynamically."),
        ("Dual-Engine Probing: ", "Google Gemini LLM primary with local heuristic fallback."),
        ("Full DB Persistence: ", "Saves interviews, Q&A turns, speech & scores in SQLAlchemy."),
        ("IDOR Protection: ", "Validates session ownership against authenticated student."),
    ], size=10.3, bullet_color=C_INDIGO, space_after=8)

    # Right Top: 3 AI Interviewer Personas
    add_rect(s10, 7.12, 3.30, 5.56, 1.72, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s10, 7.36, 3.48, 5.1, 0.30, "Interactive AI Interviewer Personas (TTS + Avatar)", size=12.0, bold=True, color=C_NAVY)
    personas = [
        ("Sophia", "Google Style", C_INDIGO, C_INDIGO_LT),
        ("Marcus", "Stripe Style", C_CYAN, C_CYAN_LT),
        ("Aria", "DeepMind Style", C_EMERALD, C_EMERALD_LT),
    ]
    for i, (pname, pstyle, pc, pbg) in enumerate(personas):
        px = 7.36 + i * 1.72
        add_rect(s10, px, 3.88, 1.56, 0.94, fill=pbg, line=pc, line_pt=0.9, rounded=True, radius=0.10)
        add_text(s10, px + 0.08, 4.02, 1.40, 0.30, pname, size=12.0, bold=True, color=pc, align=PP_ALIGN.CENTER)
        add_text(s10, px + 0.08, 4.38, 1.40, 0.28, pstyle, size=9.2, color=C_SLATE, align=PP_ALIGN.CENTER)

    # Right Bottom: Project-Defense Viva Simulator
    add_rect(s10, 7.12, 5.22, 5.56, 1.53, fill=C_NAVY, rounded=True, radius=0.06)
    add_text(s10, 7.38, 5.38, 5.1, 0.30, "Project-Defense Viva Simulator", size=12.2, bold=True, color=C_CYAN_BRT)
    add_text(s10, 7.38, 5.72, 5.05, 0.90,
             "Generates 4 targeted final-year project viva questions covering:\n"
             "  1. Architecture Trade-offs      2. Database & Data Integrity\n"
             "  3. Scaling & Bottlenecks       4. Security & Edge Cases",
             size=9.9, color=RGBColor(0xE2, 0xE8, 0xF0), line_spacing=1.32)

    add_notes(s10, "This slide shows how our interview engine is stateful, not a static quiz. It tracks weak concepts, prevents duplicate questions, supports three interviewer personas with text-to-speech, and includes a dedicated Project-Defense Viva Simulator.")

    # ------------------------------------------------------------------
    # SLIDE 11: MULTI-MODAL AI ANALYSIS (NLP, SPEECH, VISION)
    # ------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    add_chrome(s11, 11, "10  •  Multi-Modal AI Subsystems", "NLP, Speech Fluency & Computer Vision Analysis",
               "Three independent observable-signal pipelines evaluating technical depth, delivery & integrity")

    # Column 1: NLP Evaluation
    add_rect(s11, 0.65, 1.72, 3.84, 5.04, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s11, 0.65, 1.72, 3.84, 0.56, fill=C_INDIGO)
    add_text(s11, 0.88, 1.84, 3.4, 0.32, "1. NLP Answer Evaluation", size=13.0, bold=True, color=C_WHITE)

    add_bullets(s11, 0.88, 2.46, 3.38, 1.85, [
        ("Concept Coverage: ", "Stemmed/phrase matching against expected technical keywords."),
        ("Semantic Similarity: ", "TF-IDF vectorization + Cosine Similarity vs. ideal summary."),
        ("Relevance Check: ", "Length bounds & completeness validation."),
        ("Output: ", "Covered concepts, missing concepts & constructive feedback."),
    ], size=9.8, bullet_color=C_INDIGO, space_after=7)

    # Visual formula bar for NLP
    add_rect(s11, 0.88, 4.70, 3.38, 1.82, fill=C_INDIGO_LT, line=C_INDIGO_BD, line_pt=0.8, rounded=True, radius=0.08)
    add_text(s11, 1.04, 4.84, 3.06, 0.24, "WEIGHTED SCORING FORMULA", size=8.5, bold=True, color=C_INDIGO_DK)
    add_text(s11, 1.04, 5.10, 3.06, 0.44,
             "Score = 0.40 × ConceptCov\n           + 0.40 × SemSim + 0.20 × Relevance",
             size=9.1, bold=True, color=C_NAVY, line_spacing=1.22)
    # Stacked horizontal weight bar
    add_rect(s11, 1.04, 5.76, 1.22, 0.28, fill=C_INDIGO)
    add_rect(s11, 2.26, 5.76, 1.22, 0.28, fill=C_CYAN)
    add_rect(s11, 3.48, 5.76, 0.62, 0.28, fill=C_EMERALD)
    add_text(s11, 1.04, 5.78, 1.22, 0.24, "40%", size=8.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s11, 2.26, 5.78, 1.22, 0.24, "40%", size=8.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s11, 3.48, 5.78, 0.62, 0.24, "20%", size=8.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(s11, 1.04, 6.12, 3.06, 0.24, "Concept  •  Similarity  •  Relevance", size=8.2, color=C_MUTED, align=PP_ALIGN.CENTER)

    # Column 2: Speech Fluency
    add_rect(s11, 4.74, 1.72, 3.84, 5.04, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s11, 4.74, 1.72, 3.84, 0.56, fill=C_CYAN)
    add_text(s11, 4.97, 1.84, 3.4, 0.32, "2. Speech Fluency Metrics", size=13.0, bold=True, color=C_WHITE)

    add_bullets(s11, 4.97, 2.46, 3.38, 1.85, [
        ("Voice Capture: ", "Browser Web Speech API live dictation & WAV duration parsing."),
        ("Words Per Minute (WPM): ", "Measures speaking pace from word count / duration."),
        ("Filler Detection: ", "Regex counts 'um', 'uh', 'er', 'like', 'basically', 'literally', 'you know'."),
        ("Pause Estimation: ", "Observable pause ratio & fluency rating stored per answer."),
    ], size=9.8, bullet_color=C_CYAN, space_after=7)

    # Pacing thresholds card
    add_rect(s11, 4.97, 4.70, 3.38, 1.82, fill=C_CYAN_LT, line=C_CYAN, line_pt=0.8, rounded=True, radius=0.08)
    add_text(s11, 5.13, 4.84, 3.06, 0.24, "FLUENCY CLASSIFICATION BANDS", size=8.5, bold=True, color=C_CYAN)
    bands = [
        ("< 90 WPM", "Hesitant / Slow Paced", C_AMBER),
        ("120 – 160 WPM", "Optimal Target Pacing", C_EMERALD),
        ("> 180 WPM", "Rapid / Rushed Delivery", C_ROSE),
        ("> 10% Fillers", "Noticeable Filler Frequency", C_AMBER),
    ]
    for bi, (br, bl, bc) in enumerate(bands):
        by = 5.16 + bi * 0.32
        add_text(s11, 5.13, by, 1.25, 0.26, br, size=8.7, bold=True, color=bc)
        add_text(s11, 6.40, by, 1.82, 0.26, bl, size=8.7, color=C_SLATE_DARK)

    # Column 3: Computer Vision Integrity
    add_rect(s11, 8.83, 1.72, 3.84, 5.04, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s11, 8.83, 1.72, 3.84, 0.56, fill=C_EMERALD)
    add_text(s11, 9.06, 1.84, 3.4, 0.32, "3. Computer Vision Integrity", size=13.0, bold=True, color=C_WHITE)

    add_bullets(s11, 9.06, 2.46, 3.38, 1.85, [
        ("YOLOv8n Object Detector: ", "Counts persons in frame & flags distracting devices (cell phone)."),
        ("MediaPipe FaceMesh: ", "Detects 3D facial landmarks & candidate presence."),
        ("PnP 3D Head Pose: ", "Estimates Pitch, Yaw & Roll angles via OpenCV solvePnP."),
        ("Event Logging: ", "Timestamped events stored in interview_events table."),
    ], size=9.8, bullet_color=C_EMERALD, space_after=7)

    # Observable events card
    add_rect(s11, 9.06, 4.70, 3.38, 1.82, fill=C_EMERALD_LT, line=C_EMERALD, line_pt=0.8, rounded=True, radius=0.08)
    add_text(s11, 9.22, 4.84, 3.06, 0.24, "OBSERVABLE EVENTS ONLY", size=8.5, bold=True, color=C_EMERALD)
    ev_list = [
        "•  Candidate Present / Normal Posture",
        "•  Candidate Out of Frame (> 3 sec)",
        "•  Multiple Persons Detected (> 1)",
        "•  Mobile Phone / Device Detected",
        "•  Extreme Head Turn (Yaw > 35°)",
    ]
    add_text(s11, 9.22, 5.14, 3.06, 1.28, "\n".join(ev_list), size=8.8, color=C_SLATE_DARK, line_spacing=1.30)

    add_notes(s11, "Point out the exact NLP formula (40/40/20), WPM pacing bands, and how OpenCV + MediaPipe compute 3D head pose. Emphasize strictly observable events—zero emotion or dishonesty claims.")

    # ------------------------------------------------------------------
    # SLIDE 12: INTELLIGENT SUPPORT STUDIOS & REPORTING
    # ------------------------------------------------------------------
    s12 = prs.slides.add_slide(blank)
    add_chrome(s12, 12, "11  •  Mentorship & Insights", "Debugging Studio, AI Mentor & Recommendations",
               "Hands-on technical practice, 24×7 placement guidance & weighted performance analytics")

    # Top 3 cards
    studios = [
        ("AI Code Debugging Studio", "/api/v1/debugging", C_INDIGO, C_INDIGO_LT, [
            "Real-world production bugs (mutable defaults, SQL injection, memory/security).",
            "Dynamic AI challenge generation endpoint.",
            "Line tagging, text or voice diagnosis & refactored reference code.",
        ]),
        ("AI Placement Mentor Chatbot", "/api/v1/chatbot", C_CYAN, C_CYAN_LT, [
            "Dual-mode: Gemini LLM + rich offline placement knowledge base.",
            "Covers registration, eligibility cutoffs, 3-round prep & stress breathing techniques.",
            "Persistent per-student chat history & quick prompt chips.",
        ]),
        ("Institutional PDF Reports", "/api/v1/reports", C_EMERALD, C_EMERALD_LT, [
            "Automated ReportLab dossier generated on demand per student.",
            "Summarizes academics, attendance, assessments, interviews & recommendations.",
            "Downloadable directly from student & faculty portals.",
        ]),
    ]
    for i, (st, ep, accent, lt_fill, pts) in enumerate(studios):
        cx = 0.65 + i * 4.10
        add_rect(s12, cx, 1.72, 3.83, 2.55, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s12, cx, 1.72, 3.83, 0.08, fill=accent)
        add_text(s12, cx + 0.22, 1.92, 3.38, 0.32, st, size=12.5, bold=True, color=C_NAVY)
        add_pill(s12, cx + 0.22, 2.28, 1.65, 0.26, ep, fill=lt_fill, text_color=accent, size=8.0)
        add_bullets(s12, cx + 0.22, 2.66, 3.38, 1.48, pts, size=9.6, bullet_color=accent, space_after=6)

    # Bottom Card: Weighted Recommendation Engine with native bar chart
    add_rect(s12, 0.65, 4.50, 12.03, 2.28, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s12, 0.92, 4.68, 7.0, 0.32, "Weighted Performance & Training Recommendation Engine",
             size=12.8, bold=True, color=C_NAVY)
    add_text(s12, 0.92, 4.98, 5.5, 0.24, "DEFAULT INSTITUTIONAL COMPOSITE WEIGHTS", size=8.5, bold=True, color=C_MUTED)

    weights = [
        ("Technical MCQs", 0.25, C_INDIGO),
        ("Aptitude Tests", 0.20, C_CYAN),
        ("Interview / Comm.", 0.20, C_EMERALD),
        ("Coding / Problem Solving", 0.20, C_VIOLET),
        ("Attendance", 0.15, C_AMBER),
    ]
    max_bar_w = 3.20
    for wi, (wl, wt, wc) in enumerate(weights):
        wy = 5.30 + wi * 0.27
        add_text(s12, 0.92, wy, 2.10, 0.22, wl, size=9.2, color=C_SLATE_DARK)
        # Track background
        add_rect(s12, 3.08, wy + 0.04, max_bar_w, 0.14, fill=C_BG_ALT, rounded=True, radius=0.4)
        # Filled bar
        add_rect(s12, 3.08, wy + 0.04, max_bar_w * (wt / 0.25), 0.14, fill=wc, rounded=True, radius=0.4)
        add_text(s12, 6.38, wy, 0.60, 0.22, f"{int(wt*100)}%", size=9.2, bold=True, color=wc)

    # Trigger Rules right panel
    add_rect(s12, 7.35, 4.78, 5.05, 1.76, fill=C_BG_LIGHT, line=C_BORDER, line_pt=0.9, rounded=True, radius=0.06)
    add_text(s12, 7.58, 4.92, 4.6, 0.24, "AUTOMATIC INTERVENTION TRIGGERS", size=8.6, bold=True, color=C_ROSE)
    add_bullets(s12, 7.58, 5.20, 4.6, 1.24, [
        ("Technical / Aptitude < 65%: ", "Targeted topic mastery plan"),
        ("WPM < 95 / > 185 or Fillers > 6: ", "Verbal fluency coaching"),
        ("Attendance < 75%: ", "Institutional remediation warning"),
        ("Overall < 60%: ", "Flags 'Training Support Recommended'"),
    ], size=9.5, bullet_color=C_ROSE, space_after=5)

    add_notes(s12, "Highlight how all practice modules feed into the Recommendation Engine. Mentors immediately see who needs intervention, and students can download an official PDF dossier via ReportLab.")

    # ------------------------------------------------------------------
    # SLIDE 13: AI ETHICS, FALLBACK MATRIX & DATABASE DESIGN
    # ------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    add_chrome(s13, 13, "12  •  Reliability & Data", "AI Ethics, Fallback Matrix & Database Schema",
               "Scientific grounding, 3-tier zero-crash fallbacks & 3NF relational database (29 ORM models)")

    # Left: 3-tier fallback table
    add_text(s13, 0.65, 1.66, 6.4, 0.28, "3-TIER GRACEFUL FALLBACK MATRIX", size=9.5, bold=True, color=C_INDIGO)
    fb_rows = [
        ("AI Component", "Primary", "Secondary", "Deterministic Fallback"),
        ("Resume Parser", "Section NER", "PyPDF Regex", "Skill Taxonomy Dict"),
        ("Question Gen", "Gemini LLM", "Skill Templates", "Curated Question Bank"),
        ("Answer Eval", "LLM / Embeds", "TF-IDF Cosine", "Token & Keyword Ratio"),
        ("Speech STT", "Cloud / Whisper", "Web Speech API", "Manual Text Input"),
        ("Vision Detect", "YOLOv8n", "OpenCV Haar", "Browser Canvas Check"),
        ("Head Posture", "MP FaceMesh", "OpenCV Face", "Self-Check Mode"),
    ]
    ft_shape = s13.shapes.add_table(len(fb_rows), 4, Inches(0.65), Inches(1.98), Inches(6.75), Inches(3.22))
    ft = ft_shape.table
    widths = [1.55, 1.60, 1.65, 1.95]
    for ci, w in enumerate(widths):
        ft.columns[ci].width = Inches(w)
    for ri, row in enumerate(fb_rows):
        for ci, val in enumerate(row):
            cell = ft.cell(ri, ci)
            if ri == 0:
                style_cell(cell, val, size=9.0, bold=True, color=C_WHITE, fill=C_NAVY, pad_lr=0.07, pad_tb=0.07)
                set_cell_borders(cell, "0F172A")
            else:
                bg = C_WHITE if ri % 2 == 1 else C_BG_ALT
                style_cell(cell, val, size=8.7, bold=(ci == 0), color=C_INDIGO_DK if ci == 0 else C_SLATE_DARK,
                           fill=bg, pad_lr=0.07, pad_tb=0.05)
                set_cell_borders(cell, "E2E8F0")

    # Ethics Callout Box below table
    add_rect(s13, 0.65, 5.44, 6.75, 1.32, fill=C_AMBER_LT, line=C_AMBER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s13, 0.88, 5.58, 6.3, 0.28, "ETHICAL AI & IEEE COMPLIANCE PRINCIPLES", size=9.0, bold=True, color=C_AMBER)
    add_bullets(s13, 0.88, 5.88, 6.3, 0.80, [
        ("No Pseudo-Science: ", "Never claims to detect honesty, deception, or emotions."),
        ("Observable Signals Only: ", "Face presence %, head yaw angle, WPM & filler count."),
    ], size=9.6, bullet_color=C_AMBER, space_after=4)

    # Right: 3NF Database Schema Domains
    add_text(s13, 7.68, 1.66, 5.0, 0.28, "3NF DATABASE DOMAINS  (29 ORM MODELS)", size=9.5, bold=True, color=C_EMERALD)
    domains = [
        ("Identity & Academics (8)", C_INDIGO, "roles, users, students, trainers, courses, batches, batch_students, attendance"),
        ("Tests & Placement (9)", C_CYAN, "tests, questions, test_attempts, test_answers, companies, job_roles, job_requirements, applications, placement_rounds"),
        ("Resumes & AI Interviews (8)", C_EMERALD, "resumes, resume_skills, interviews, interview_questions, interview_answers, speech_analysis, vision_analysis, interview_events"),
        ("Analytics, Logs & Chat (4)", C_VIOLET, "performance_metrics, recommendations, audit_logs, student_chat_messages"),
    ]
    for di, (dtitle, dc, dtables) in enumerate(domains):
        dy = 1.98 + di * 1.22
        add_rect(s13, 7.68, dy, 5.00, 1.06, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s13, 7.68, dy, 0.10, 1.06, fill=dc)
        add_text(s13, 7.92, dy + 0.12, 4.6, 0.26, dtitle, size=10.5, bold=True, color=dc)
        add_text(s13, 7.92, dy + 0.40, 4.6, 0.56, dtables, size=8.8, color=C_SLATE, line_spacing=1.22)

    add_notes(s13, "Explain two strengths examiners love: (1) our 3-tier fallback matrix means the system never crashes during a live viva even without internet or GPU; (2) our 3NF relational schema cleanly separates 29 SQLAlchemy ORM models.")

    # ------------------------------------------------------------------
    # SLIDE 14: TESTING, IMPLEMENTATION & LIVE DEMO
    # ------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    add_chrome(s14, 14, "13  •  Verification & Demo", "Testing, Implementation & Live Screenshots",
               "Comprehensive Pytest coverage and live running FastAPI deployment on port 8080")

    # Top KPI Strip
    kpis = [
        ("12", "Modular FastAPI\nRoute Files", C_INDIGO),
        ("59", "REST API\nEndpoints", C_CYAN),
        ("18", "Automated Pytest\nTest Modules", C_EMERALD),
        ("8080", "Local Server Port\n(/docs & Portal)", C_VIOLET),
    ]
    for ki, (kv, kl, kc) in enumerate(kpis):
        kx = 0.65 + ki * 3.06
        add_rect(s14, kx, 1.68, 2.86, 1.12, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.08)
        add_rect(s14, kx, 1.68, 0.10, 1.12, fill=kc)
        add_text(s14, kx + 0.28, 1.84, 1.05, 0.72, kv, size=24, bold=True, color=kc, valign=MSO_ANCHOR.MIDDLE)
        add_text(s14, kx + 1.32, 1.90, 1.40, 0.66, kl, size=9.6, color=C_SLATE_DARK, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)

    # Left: Automated Test Suites
    add_rect(s14, 0.65, 3.06, 5.55, 3.70, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s14, 0.90, 3.24, 5.1, 0.30, "18 Automated Test Suites (backend/tests/)", size=12.2, bold=True, color=C_NAVY)
    add_bullets(s14, 0.90, 3.64, 5.05, 2.95, [
        ("Auth & Security: ", "auth_rbac, registration_and_isolation, stability_and_auth_fixes"),
        ("Core & Placement: ", "core_system, placement_workflow, institutional_onboarding, end_to_end_workflow"),
        ("Resume & Analytics: ", "resume_skills, performance_recommendations, reports_pdf, notifications_and_email"),
        ("AI Interviews: ", "ai_evaluation, ai_models_advanced, adaptive_interview_statemachine, gemini_integration"),
        ("Multi-Modal & Chat: ", "speech_audio_workflow, vision_proctoring, chatbot"),
    ], size=9.6, bullet_color=C_EMERALD, space_after=8, line_spacing=1.18)

    # Right: Clean placeholder slots for live UI screenshots
    add_rect(s14, 6.46, 3.06, 6.22, 3.70, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s14, 6.72, 3.24, 5.7, 0.30, "Insert Live App Screenshots Here (http://127.0.0.1:8080/)", size=11.5, bold=True, color=C_NAVY)

    shots = [
        ("1. Student Dashboard", "Metrics, attendance & readiness"),
        ("2. Resume & Eligibility", "Parsed skills & job match cards"),
        ("3. AI Mock Interview", "Avatar, voice & webcam proctor"),
        ("4. PDF Report / Admin", "ReportLab dossier & overview"),
    ]
    sc_coords = [(6.72, 3.66), (9.65, 3.66), (6.72, 5.20), (9.65, 5.20)]
    for (st, sd), (sx, sy) in zip(shots, sc_coords):
        add_rect(s14, sx, sy, 2.75, 1.36, fill=C_BG_ALT, line=C_INDIGO_BD, line_pt=1.0, rounded=True, radius=0.06)
        add_text(s14, sx + 0.14, sy + 0.38, 2.47, 0.30, st, size=10.2, bold=True, color=C_INDIGO_DK, align=PP_ALIGN.CENTER)
        add_text(s14, sx + 0.14, sy + 0.72, 2.47, 0.36, sd, size=8.6, color=C_MUTED, align=PP_ALIGN.CENTER)

    add_notes(s14, "Before presenting, capture 4 screenshots from your running portal at http://127.0.0.1:8080/ and drop them over the four dashed placeholder cards on the right. Mention the 18 Pytest test suites covering auth, AI, speech, vision, PDF reports, and end-to-end flows.")

    # ------------------------------------------------------------------
    # SLIDE 15: CONCLUSION & FUTURE SCOPE (Dark Closing Slide)
    # ------------------------------------------------------------------
    s15 = prs.slides.add_slide(blank)
    set_slide_bg(s15, C_NAVY)
    add_rect(s15, 0, 0, 13.333, 0.08, fill=C_CYAN_BRT)
    add_rect(s15, 0, 0, 4.5, 0.08, fill=C_INDIGO)

    add_text(s15, 0.75, 0.45, 8.0, 0.28, "14  •  SUMMARY & ROADMAP", size=9.5, bold=True, color=C_CYAN_BRT)
    add_text(s15, 0.75, 0.72, 11.8, 0.52, "Conclusion & Future Enhancements", size=28, bold=True, color=C_WHITE)
    add_rect(s15, 0.75, 1.32, 11.83, 0.015, fill=RGBColor(0x33, 0x41, 0x55))

    # Left Card: Conclusion
    add_rect(s15, 0.75, 1.66, 5.70, 3.85, fill=C_NAVY_CARD, line=RGBColor(0x33, 0x41, 0x55), line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s15, 0.75, 1.66, 5.70, 0.08, fill=C_EMERALD_BRT)
    add_text(s15, 1.04, 1.92, 5.1, 0.36, "Key Achievements & Conclusion", size=14.5, bold=True, color=C_EMERALD_BRT)
    add_bullets(s15, 1.04, 2.42, 5.1, 2.85, [
        "Unified Admin, Trainer & Student placement lifecycle on one secure web platform.",
        "Replaced manual screening with transparent, deterministic eligibility rules.",
        "Delivered explainable multi-modal AI mock interviews (NLP + Speech + Vision).",
        "Built 3-tier fallbacks ensuring zero-crash reliability even offline or without GPU.",
        "Produced automated PDF dossiers & early-intervention recommendations backed by 29 models & 18 test suites.",
    ], size=10.6, color=RGBColor(0xE2, 0xE8, 0xF0), bullet_color=C_EMERALD_BRT, space_after=10, line_spacing=1.22, bullet_char="✔ ")

    # Right Card: Future Scope
    add_rect(s15, 6.88, 1.66, 5.70, 3.85, fill=C_NAVY_CARD, line=RGBColor(0x33, 0x41, 0x55), line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s15, 6.88, 1.66, 5.70, 0.08, fill=C_CYAN_BRT)
    add_text(s15, 7.17, 1.92, 5.1, 0.36, "Future Scope & Enhancements", size=14.5, bold=True, color=C_CYAN_BRT)
    add_bullets(s15, 7.17, 2.42, 5.1, 2.85, [
        "Server-side Whisper STT for full uploaded-audio transcription & exact silence segmentation.",
        "Sandboxed live code execution environment for coding tests & debugging fixes.",
        "Dockerized cloud deployment with managed MySQL & HTTPS for universal mic/camera access.",
        "Automated email, WhatsApp & SMS alerts for drive deadlines and shortlists.",
        "Mobile-native companion app & institutional LMS/ERP integration.",
    ], size=10.6, color=RGBColor(0xE2, 0xE8, 0xF0), bullet_color=C_CYAN_BRT, space_after=10, line_spacing=1.22, bullet_char="▸ ")

    # Thank You Strip
    add_rect(s15, 0.75, 5.82, 11.83, 1.05, fill=RGBColor(0x1E, 0x29, 0x52), line=C_INDIGO, line_pt=1.2, rounded=True, radius=0.08)
    add_text(s15, 1.05, 5.96, 11.23, 0.42, "Thank You!  Questions & Discussion",
             size=20, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_text(s15, 1.05, 6.40, 11.23, 0.32,
             "AITPMS  •  AI-Powered Training & Placement Management System  •  Live Demo: http://127.0.0.1:8080/",
             size=10.0, color=RGBColor(0xC7, 0xD2, 0xFE), align=PP_ALIGN.CENTER)

    add_notes(s15, "Conclude by summarizing the real-world value delivered today and outlining realistic next steps like server-side Whisper STT, live code execution sandbox, Dockerized HTTPS deployment, and automated drive notifications. Open the floor for questions.")

    prs.save(output_path)
    print(f"Successfully generated: {output_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    out_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "AITPMS_Project_Presentation.pptx")
    build_ppt(out_file)
