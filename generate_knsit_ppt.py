"""
Generate the 18-slide KNS Institute of Technology (CSE) Major Project Presentation
following the exact slide structure, titles, team details, literature survey,
methodology, results, discussion, applications, limitations, future enhancements,
conclusion, and references — rendered with a clean, modern academic design.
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
# DESIGN SYSTEM (16:9 WIDESCREEN)
# ==============================================================================
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
TOTAL_SLIDES = 18

FONT_FAMILY = "Calibri"

# Palette — Crisp Academic Executive Theme
C_NAVY        = RGBColor(0x0F, 0x17, 0x2A)
C_NAVY_CARD   = RGBColor(0x1E, 0x29, 0x3B)
C_SLATE_DARK  = RGBColor(0x1E, 0x29, 0x3B)
C_SLATE       = RGBColor(0x47, 0x55, 0x69)
C_MUTED       = RGBColor(0x64, 0x74, 0x8B)
C_BORDER      = RGBColor(0xE2, 0xE8, 0xF0)
C_BG_LIGHT    = RGBColor(0xF8, 0xFA, 0xFC)
C_BG_ALT      = RGBColor(0xF1, 0xF5, 0xF9)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)

C_CRIMSON     = RGBColor(0x99, 0x1B, 0x1B)  # KNSIT formal accent
C_CRIMSON_LT  = RGBColor(0xFE, 0xF2, 0xF2)
C_INDIGO      = RGBColor(0x37, 0x30, 0xA3)
C_INDIGO_BRT  = RGBColor(0x4F, 0x46, 0xE5)
C_INDIGO_LT   = RGBColor(0xEE, 0xF2, 0xFF)
C_INDIGO_BD   = RGBColor(0xC7, 0xD2, 0xFE)

C_CYAN        = RGBColor(0x02, 0x84, 0xC7)
C_CYAN_LT     = RGBColor(0xE0, 0xF2, 0xFE)
C_CYAN_BRT    = RGBColor(0x38, 0xBD, 0xF8)

C_EMERALD     = RGBColor(0x05, 0x96, 0x69)
C_EMERALD_LT  = RGBColor(0xEC, 0xFD, 0xF5)
C_EMERALD_BRT = RGBColor(0x34, 0xD3, 0x99)

C_AMBER       = RGBColor(0xB4, 0x53, 0x09)
C_AMBER_LT    = RGBColor(0xFF, 0xFB, 0xEB)
C_AMBER_BD    = RGBColor(0xFD, 0xE6, 0x8A)

C_VIOLET      = RGBColor(0x6D, 0x28, 0xD9)
C_VIOLET_LT   = RGBColor(0xF5, 0xF3, 0xFF)

C_ROSE        = RGBColor(0xBE, 0x12, 0x3C)
C_ROSE_LT     = RGBColor(0xFF, 0xF1, 0xF2)


# ==============================================================================
# HELPERS
# ==============================================================================
def set_slide_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill=None, line=None, line_pt=1.0,
             rounded=False, radius=0.06, dashed=False):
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
        if dashed:
            ln = shp._element.spPr.find(
                "{http://schemas.openxmlformats.org/drawingml/2006/main}ln"
            )
            if ln is not None:
                ln.append(parse_xml(f'<a:prstDash {nsdecls("a")} val="dash"/>'))
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_oval(slide, x, y, w, h, fill=None, line=None, line_pt=1.0, dashed=False):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    else:
        shp.fill.background()
    if line is not None:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_pt)
        if dashed:
            ln = shp._element.spPr.find(
                "{http://schemas.openxmlformats.org/drawingml/2006/main}ln"
            )
            if ln is not None:
                ln.append(parse_xml(f'<a:prstDash {nsdecls("a")} val="dash"/>'))
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_text(slide, x, y, w, h, text, size=12, bold=False, italic=False,
             color=C_SLATE_DARK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
             line_spacing=1.20):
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


def add_bullets(slide, x, y, w, h, items, size=11.0, color=C_SLATE,
                bullet_color=C_INDIGO_BRT, space_after=6, line_spacing=1.18,
                bullet_char="▸ "):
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

        rb = p.add_run()
        rb.text = bullet_char
        rb.font.name = FONT_FAMILY
        rb.font.size = Pt(size)
        rb.font.bold = True
        rb.font.color.rgb = bullet_color

        if isinstance(item, tuple):
            prefix, rest = item
            rp = p.add_run()
            rp.text = prefix
            rp.font.name = FONT_FAMILY
            rp.font.size = Pt(size)
            rp.font.bold = True
            rp.font.color.rgb = C_NAVY
            rt = p.add_run()
            rt.text = rest
            rt.font.name = FONT_FAMILY
            rt.font.size = Pt(size)
            rt.font.color.rgb = color
        else:
            rt = p.add_run()
            rt.text = item
            rt.font.name = FONT_FAMILY
            rt.font.size = Pt(size)
            rt.font.color.rgb = color
    return tb


def add_pill(slide, x, y, w, h, text, fill=C_INDIGO_LT, text_color=C_INDIGO,
             line=None, size=9.2, bold=True):
    shp = add_rect(slide, x, y, w, h, fill=fill, line=line, line_pt=0.8,
                   rounded=True, radius=0.45)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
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
    slide.notes_slide.notes_text_frame.text = text


def add_chrome(slide, slide_num, title, section_label=None, subtitle=None):
    set_slide_bg(slide, C_BG_LIGHT)
    # Top slim accent bar
    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_NAVY)
    add_rect(slide, 0, 0, 3.6, 0.08, fill=C_CRIMSON)
    add_rect(slide, 3.6, 0, 2.2, 0.08, fill=C_INDIGO_BRT)

    if section_label:
        add_text(slide, 0.65, 0.28, 9.5, 0.26, section_label.upper(),
                 size=9.2, bold=True, color=C_CRIMSON)
    add_text(slide, 0.65, 0.52, 12.0, 0.48, title,
             size=24.5, bold=True, color=C_NAVY)
    if subtitle:
        add_text(slide, 0.65, 1.00, 12.0, 0.30, subtitle, size=11.0, color=C_MUTED)
        add_rect(slide, 0.65, 1.35, 12.03, 0.015, fill=C_BORDER)
    else:
        add_rect(slide, 0.65, 1.12, 12.03, 0.015, fill=C_BORDER)

    # Footer
    add_rect(slide, 0.65, 7.02, 12.03, 0.012, fill=C_BORDER)
    add_text(slide, 0.65, 7.08, 9.8, 0.26,
             "KNSIT  •  Dept. of CSE  |  AI-Powered Training and Placement Management System",
             size=8.5, color=C_MUTED)
    add_text(slide, 11.4, 7.08, 1.28, 0.26,
             f"{slide_num} / {TOTAL_SLIDES}",
             size=8.5, bold=True, color=C_NAVY, align=PP_ALIGN.RIGHT)


def style_cell(cell, text, size=9.4, bold=False, color=C_SLATE_DARK,
               fill=None, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE,
               pad_lr=0.09, pad_tb=0.05):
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


def set_cell_borders(cell, border_color="CBD5E1", width="9525"):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("lnL", "lnR", "lnT", "lnB"):
        existing = tcPr.find(f"{{{tcPr.nsmap['a']}}}{tag}")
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
# BUILD 18-SLIDE KNSIT PRESENTATION
# ==============================================================================
def build_knsit_ppt(output_path: str):
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    blank = prs.slide_layouts[6]

    # ------------------------------------------------------------------
    # SLIDE 1: TITLE SLIDE (KNS INSTITUTE OF TECHNOLOGY)
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, C_WHITE)

    # Top and bottom formal border bars
    add_rect(s1, 0, 0, 13.333, 0.14, fill=C_NAVY)
    add_rect(s1, 0, 0.14, 13.333, 0.05, fill=C_CRIMSON)
    add_rect(s1, 0, 7.34, 13.333, 0.16, fill=C_NAVY)
    add_rect(s1, 0, 7.29, 13.333, 0.05, fill=C_CRIMSON)

    # Logo guide placeholders (so user can drop in VTU & KNSIT logos easily)
    vtu = add_oval(s1, 0.65, 0.45, 1.38, 1.38, fill=C_BG_LIGHT, line=C_BORDER, line_pt=1.2, dashed=True)
    tf = vtu.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = "Insert\nVTU Logo"; r.font.name = FONT_FAMILY; r.font.size = Pt(9.5); r.font.color.rgb = C_MUTED

    kns = add_oval(s1, 11.30, 0.45, 1.38, 1.38, fill=C_BG_LIGHT, line=C_BORDER, line_pt=1.2, dashed=True)
    tf = kns.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = "Insert\nKNSIT Logo"; r.font.name = FONT_FAMILY; r.font.size = Pt(9.5); r.font.color.rgb = C_MUTED

    # College Header
    add_text(s1, 2.20, 0.56, 8.93, 0.52,
             "KNS INSTITUTE OF TECHNOLOGY",
             size=28, bold=True, color=RGBColor(0x7C, 0x2D, 0x12), align=PP_ALIGN.CENTER)
    add_text(s1, 2.20, 1.12, 8.93, 0.34,
             "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING",
             size=13.5, bold=True, color=C_CRIMSON, align=PP_ALIGN.CENTER)
    add_text(s1, 2.20, 1.50, 8.93, 0.30,
             "MAJOR PROJECT PRESENTATION ON",
             size=12.0, bold=True, color=C_SLATE_DARK, align=PP_ALIGN.CENTER)

    # Highlighted Project Title Card
    add_rect(s1, 1.15, 2.04, 11.03, 1.25, fill=C_NAVY, rounded=True, radius=0.10)
    add_rect(s1, 1.15, 2.04, 11.03, 0.08, fill=C_CRIMSON)
    add_text(s1, 1.40, 2.28, 10.53, 0.78,
             "“AI-Powered Training and Placement Management System”",
             size=25.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    # Guide Card
    add_rect(s1, 3.65, 3.60, 6.03, 1.18, fill=C_BG_LIGHT, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.08)
    add_text(s1, 3.85, 3.74, 5.63, 0.28, "UNDER THE GUIDANCE OF",
             size=8.8, bold=True, color=C_CRIMSON, align=PP_ALIGN.CENTER)
    add_text(s1, 3.85, 4.00, 5.63, 0.34, "Mrs. Padmini",
             size=15.0, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
    add_text(s1, 3.85, 4.35, 5.63, 0.30, "Associate Professor, Department of CSE, KNSIT",
             size=11.0, color=C_SLATE, align=PP_ALIGN.CENTER)

    # Presented By Table Card
    add_rect(s1, 2.65, 5.05, 8.03, 1.98, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s1, 2.65, 5.05, 8.03, 0.42, fill=C_INDIGO)
    add_text(s1, 2.65, 5.10, 8.03, 0.32, "PRESENTED BY",
             size=11.0, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    team = [
        ("Prashant", "1KN23CS069"),
        ("Shrishail", "1KN23CS085"),
        ("V M Bharath Kumar", "1KN23CS103"),
        ("Venkatesh", "1KN23CS106"),
    ]
    for ti, (tname, tusn) in enumerate(team):
        ty = 5.58 + ti * 0.34
        if ti % 2 == 1:
            add_rect(s1, 2.85, ty - 0.02, 7.63, 0.31, fill=C_BG_ALT)
        add_text(s1, 3.35, ty, 3.6, 0.28, tname, size=12.0, bold=True, color=C_NAVY)
        add_text(s1, 7.25, ty, 2.8, 0.28, tusn, size=12.0, bold=True, color=C_INDIGO, align=PP_ALIGN.RIGHT)

    add_notes(s1, "Good morning everyone. We are students of the Department of Computer Science and Engineering, KNS Institute of Technology, guided by Mrs. Padmini. Today we are presenting our major project: 'AI-Powered Training and Placement Management System' (AI-TPMS). Team members: Prashant (1KN23CS069), Shrishail (1KN23CS085), V M Bharath Kumar (1KN23CS103), and Venkatesh (1KN23CS106). Note: Drop your VTU and KNSIT logos into the two top circular placeholders.")

    # ------------------------------------------------------------------
    # SLIDE 2: ABSTRACT
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    add_chrome(s2, 2, "Abstract", "Section 01  •  Executive Summary")

    add_rect(s2, 0.65, 1.48, 12.03, 3.85, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s2, 0.65, 1.48, 0.12, 3.85, fill=C_INDIGO_BRT)

    abstract_paras = [
        "The AI-Powered Training and Placement Management System (AI-TPMS) is an integrated, role-based web platform designed to streamline institutional placement operations and prepare students for technical and HR interviews in a structured, interactive environment.",
        "Built with a FastAPI (Python) backend, SQLAlchemy relational database (SQLite / MySQL), and a modern responsive web interface, the system brings together student management, attendance tracking, PDF resume parsing, deterministic placement eligibility verification, online aptitude and technical assessments, and AI-assisted mock interviews.",
        "Multi-modal AI techniques power the preparation workflow: NLP (TF-IDF & cosine similarity) evaluates technical answer quality, speech fluency analysis computes speaking rate (WPM) and filler words, YOLOv8n with MediaPipe FaceMesh monitors observable webcam presence and 3D head orientation, and ReportLab generates downloadable PDF performance dossiers.",
        "The main objective of AI-TPMS is to reduce manual placement effort, improve eligibility transparency, and deliver accessible, explainable feedback so students clearly understand their strengths and areas for improvement.",
    ]
    tb = s2.shapes.add_textbox(Inches(1.05), Inches(1.74), Inches(11.30), Inches(3.38))
    tf = tb.text_frame; tf.word_wrap = True
    for i, para in enumerate(abstract_paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        p.line_spacing = 1.32
        r = p.add_run()
        r.text = para
        r.font.name = FONT_FAMILY
        r.font.size = Pt(12.2)
        r.font.color.rgb = C_SLATE_DARK

    # Bottom highlight strip
    pills_abs = [
        ("Python & FastAPI", C_INDIGO_LT, C_INDIGO),
        ("Resume Parsing (PyPDF)", C_CYAN_LT, C_CYAN),
        ("NLP Answer Evaluation", C_EMERALD_LT, C_EMERALD),
        ("Speech Fluency (WPM)", C_VIOLET_LT, C_VIOLET),
        ("YOLOv8n + MediaPipe CV", C_AMBER_LT, C_AMBER),
        ("ReportLab PDF Dossier", C_CRIMSON_LT, C_CRIMSON),
    ]
    for i, (ptxt, pbg, pfg) in enumerate(pills_abs):
        add_pill(s2, 0.65 + i * 2.02, 5.66, 1.90, 0.44, ptxt, fill=pbg, text_color=pfg, size=8.6)

    # Key metrics footer cards
    abs_stats = [
        ("3 Roles", "Admin • Trainer • Student", C_INDIGO),
        ("29 Models", "3NF Relational Database", C_CYAN),
        ("59 APIs", "Across 12 Route Modules", C_EMERALD),
        ("18 Suites", "Automated Pytest Checks", C_CRIMSON),
    ]
    for i, (sv, sl, sc) in enumerate(abs_stats):
        sx = 0.65 + i * 3.06
        add_rect(s2, sx, 6.26, 2.86, 0.62, fill=C_WHITE, line=C_BORDER, line_pt=0.9, rounded=True, radius=0.10)
        add_text(s2, sx + 0.16, 6.32, 1.25, 0.50, sv, size=14.0, bold=True, color=sc, valign=MSO_ANCHOR.MIDDLE)
        add_text(s2, sx + 1.28, 6.32, 1.48, 0.50, sl, size=8.6, color=C_MUTED, valign=MSO_ANCHOR.MIDDLE)

    add_notes(s2, "Note: Updated the abstract from the earlier draft (which mentioned 'Real-Time AI Interview Coach') so it accurately reflects the complete AI-Powered Training and Placement Management System.")

    # ------------------------------------------------------------------
    # SLIDE 3: INTRODUCTION
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    add_chrome(s3, 3, "Introduction", "Section 02  •  Background",
               "Bridging academic placement administration with AI-driven interview readiness")

    add_rect(s3, 0.65, 1.58, 7.60, 4.10, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s3, 0.65, 1.58, 7.60, 0.08, fill=C_INDIGO_BRT)
    intro_pts = [
        ("Beyond Technical Knowledge: ", "Strong subject knowledge alone may not be enough to perform well in campus interviews."),
        ("Communication & Confidence: ", "Students need structured practice answering technical and HR questions clearly and concisely."),
        ("Limits of Traditional Practice: ", "Manual mock interviews require mentors, fixed schedules, and high administrative effort."),
        ("Fragmented Placement Tracking: ", "Managing eligibility, attendance, tests, and resumes manually leads to delays and errors."),
        ("Role of Artificial Intelligence: ", "AI automates resume skill extraction, tailored question generation, and consistent answer evaluation."),
        ("Multi-Modal Interaction: ", "Speech fluency metrics and computer vision (YOLOv8n + MediaPipe) create a realistic mock interview experience."),
        ("Unified Solution: ", "AI-TPMS brings placement administration and AI interview preparation together in one web application."),
    ]
    add_bullets(s3, 0.92, 1.84, 7.06, 3.68, intro_pts, size=10.8, bullet_color=C_INDIGO_BRT, space_after=9, line_spacing=1.20)

    # Right column: Pillars
    pillars = [
        ("Placement Cell", "Courses, batches, attendance, companies, job roles & eligibility rules", C_INDIGO, C_INDIGO_LT),
        ("Student Prep", "Resume parser, ATS gap check, timed MCQs, coding debugging & mentor chat", C_CYAN, C_CYAN_LT),
        ("AI Evaluation", "Adaptive mock interviews, NLP scoring, WPM/fillers & webcam integrity", C_EMERALD, C_EMERALD_LT),
    ]
    for i, (pt, pd, pc, pbg) in enumerate(pillars):
        py = 1.58 + i * 1.41
        add_rect(s3, 8.55, py, 4.13, 1.24, fill=pbg, line=pc, line_pt=0.9, rounded=True, radius=0.08)
        add_text(s3, 8.80, py + 0.16, 3.65, 0.30, pt, size=13.0, bold=True, color=pc)
        add_text(s3, 8.80, py + 0.50, 3.65, 0.62, pd, size=10.0, color=C_SLATE_DARK, line_spacing=1.22)

    # Definition Callout
    add_rect(s3, 0.65, 5.90, 12.03, 0.92, fill=C_NAVY, rounded=True, radius=0.08)
    add_text(s3, 0.95, 6.02, 2.0, 0.28, "DEFINITION", size=9.2, bold=True, color=C_CYAN_BRT)
    add_text(s3, 0.95, 6.26, 11.45, 0.48,
             "An AI-Powered Training and Placement Management System is a software platform that integrates institutional placement workflows with artificial intelligence to automate eligibility checking, simulate realistic interviews, evaluate responses, and deliver personalized career feedback.",
             size=10.8, color=C_WHITE, line_spacing=1.20)

    add_notes(s3, "Introduce the motivation behind AI-TPMS and close with the clear definition box at the bottom.")

    # ------------------------------------------------------------------
    # SLIDE 4: PROBLEM STATEMENT
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    add_chrome(s4, 4, "Problem Statement", "Section 03  •  Need for the System")

    # Central statement banner
    add_rect(s4, 0.65, 1.48, 12.03, 1.46, fill=C_CRIMSON_LT, line=C_CRIMSON, line_pt=1.2, rounded=True, radius=0.08)
    add_text(s4, 0.95, 1.66, 11.43, 0.26, "CORE PROBLEM STATEMENT", size=9.2, bold=True, color=C_CRIMSON)
    add_text(s4, 0.95, 1.94, 11.43, 0.88,
             "Students often have limited opportunities to practice realistic interviews and receive consistent, structured feedback. Manual evaluation varies between interviewers, basic question banks fail to assess spoken or written responses, and placement teams rely on scattered manual processes to track eligibility and student readiness. An integrated AI-assisted system is needed to unify placement management, question generation, response evaluation, and actionable reporting.",
             size=12.0, color=C_NAVY, line_spacing=1.26)

    # 4 Breakdown Cards
    probs = [
        ("01", "Limited Realistic Practice", C_INDIGO,
         "Students rarely get repeated, role-specific mock interview sessions before actual campus recruitment drives."),
        ("02", "Inconsistent Manual Evaluation", C_CYAN,
         "Scores and feedback vary across interviewers without standardized rubrics for concept coverage or fluency."),
        ("03", "Passive Question Banks", C_AMBER,
         "Static online MCQs and PDF banks do not evaluate a candidate's explanation, communication pace, or filler words."),
        ("04", "Manual Eligibility & Tracking", C_ROSE,
         "Screening CGPA, attendance, backlogs, and resume skills across spreadsheets is time-consuming and lacks transparency."),
    ]
    pcoords = [(0.65, 3.24), (6.80, 3.24), (0.65, 5.08), (6.80, 5.08)]
    for (num, ph, pc, pb), (px, py) in zip(probs, pcoords):
        add_rect(s4, px, py, 5.88, 1.62, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s4, px, py, 0.10, 1.62, fill=pc)
        add_pill(s4, px + 0.28, py + 0.24, 0.54, 0.34, num, fill=C_BG_ALT, text_color=pc, size=10.0)
        add_text(s4, px + 0.94, py + 0.25, 4.65, 0.34, ph, size=13.0, bold=True, color=C_NAVY)
        add_text(s4, px + 0.28, py + 0.72, 5.30, 0.72, pb, size=10.6, color=C_SLATE, line_spacing=1.24)

    add_notes(s4, "State the core problem clearly in one paragraph, then briefly highlight the four specific gaps our project addresses.")

    # ------------------------------------------------------------------
    # SLIDE 5: LITERATURE SURVEY (Papers 1–7)
    # ------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    add_chrome(s5, 5, "Literature Survey", "Section 04  •  Prior Work (Papers 1 – 7 of 15)")

    lit_1 = [
        ("1", "AI-Driven Mock Interviews", "Abhay Dayal et al. (2025)", "Large-scale user data", "Improved confidence & performance"),
        ("2", "Mock Interview Simulator", "Balasaheb Jadhav et al. (2024)", "MediaPipe pose estimation & GPT", "Evaluates verbal & non-verbal cues"),
        ("3", "Multimodal AI Coach", "Kalyani P. Karule et al. (2024)", "NLP, CV & speech processing", "Real-time posture & facial analysis"),
        ("4", "AIced-Prep Evaluator", "Mythili K. Krithika et al. (2024)", "RAG and LLMs for questions", "Prevents repetition with vector search"),
        ("5", "AI TalentSuite", "Ramesh S. Nayak et al. (2024)", "Resume optimization & exam monitoring", "Vision/speech feedback for ATS"),
        ("6", "Competitive Prog. Support", "Bhakti S. Puranik et al. (2024)", "AI guidance for coding prep", "Real-time debugging assistance"),
        ("7", "AI Powered Platform", "Sneha Gunjari et al. (2024)", "Workflow & recruitment optimization", "Analytics for candidates & recruiters"),
    ]
    t5_shape = s5.shapes.add_table(8, 5, Inches(0.65), Inches(1.42), Inches(12.03), Inches(5.30))
    t5 = t5_shape.table
    for ci, w in enumerate([0.75, 2.75, 2.65, 3.00, 2.88]):
        t5.columns[ci].width = Inches(w)

    hdr = ["Sr. No.", "Title", "Author (Year)", "Methodology / Features", "Key Findings / Outcomes"]
    for ci, h in enumerate(hdr):
        c = t5.cell(0, ci)
        style_cell(c, h, size=10.0, bold=True, color=C_WHITE, fill=C_NAVY,
                   align=PP_ALIGN.CENTER if ci == 0 else PP_ALIGN.LEFT, pad_tb=0.08)
        set_cell_borders(c, "0F172A")

    for ri, row in enumerate(lit_1, start=1):
        bg = C_WHITE if ri % 2 == 1 else C_BG_ALT
        for ci, val in enumerate(row):
            c = t5.cell(ri, ci)
            style_cell(c, val, size=9.6, bold=(ci in (0, 1)),
                       color=C_INDIGO if ci == 0 else (C_NAVY if ci == 1 else C_SLATE_DARK),
                       fill=bg, align=PP_ALIGN.CENTER if ci == 0 else PP_ALIGN.LEFT)
            set_cell_borders(c, "CBD5E1")

    add_notes(s5, "First half of our 15-paper literature survey (2024–2025). Note how prior works typically solve isolated pieces—either interview simulation, resume screening, coding help, or analytics—motivating our integrated platform.")

    # ------------------------------------------------------------------
    # SLIDE 6: LITERATURE SURVEY (Cont. Papers 8–15)
    # ------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    add_chrome(s6, 6, "Literature Survey (Cont.)", "Section 04  •  Prior Work (Papers 8 – 15 of 15)")

    lit_2 = [
        ("8", "Real-Time Simulation App", "Samika R. Jagtap et al. (2024)", "Voice & facial analysis app", "Real-time eye contact & expression eval"),
        ("9", "PrepSmart Application", "Dr. J. Mamthapandi et al. (2023)", "ML and Computer Vision", "Immersive practice with verbal cues"),
        ("10", "AI Mock Interview Bot", "Joel Manuel C J et al. (2023)", "NLP chatbot based on resumes", "Performance scoring & analysis"),
        ("11", "Emotion & Confidence Analysis", "M. Bhavana Amruth et al. (2023)", "CNN and RNN models", "Objective facial & speech metrics"),
        ("12", "Interview Hub Voice Agent", "Anubhav Singh et al. (2024)", "Voice-based AI agent", "Instant feedback & multilingual support"),
        ("13", "Mock Interview Evaluator", "Shashank V. Golarik et al. (2023)", "Facial, speech & emotion analysis", "Comprehensive performance reports"),
        ("14", "AI-Based Interview App", "Mythili K. Krithika et al. (2022)", "Sentiment analysis & ML", "Classifies responses as pos/neg/neutral"),
        ("15", "Virtual Interview Platform", "Aditi Nagpure et al. (2023)", "Automated NLP / Speech-to-text", "Reduces human bias in recruitment"),
    ]
    t6_shape = s6.shapes.add_table(9, 5, Inches(0.65), Inches(1.42), Inches(12.03), Inches(5.36))
    t6 = t6_shape.table
    for ci, w in enumerate([0.75, 2.75, 2.65, 3.00, 2.88]):
        t6.columns[ci].width = Inches(w)

    for ci, h in enumerate(hdr):
        c = t6.cell(0, ci)
        style_cell(c, h, size=10.0, bold=True, color=C_WHITE, fill=C_NAVY,
                   align=PP_ALIGN.CENTER if ci == 0 else PP_ALIGN.LEFT, pad_tb=0.08)
        set_cell_borders(c, "0F172A")

    for ri, row in enumerate(lit_2, start=1):
        bg = C_WHITE if ri % 2 == 1 else C_BG_ALT
        for ci, val in enumerate(row):
            c = t6.cell(ri, ci)
            style_cell(c, val, size=9.4, bold=(ci in (0, 1)),
                       color=C_INDIGO if ci == 0 else (C_NAVY if ci == 1 else C_SLATE_DARK),
                       fill=bg, align=PP_ALIGN.CENTER if ci == 0 else PP_ALIGN.LEFT, pad_tb=0.04)
            set_cell_borders(c, "CBD5E1")

    add_notes(s6, "Second half of our literature survey (papers 8–15). Key takeaway / research gap: unlike emotion-claiming systems, AI-TPMS focuses on explainable observable signals (presence, head pose, WPM, filler words) and unifies placement ERP + resume parsing + assessments + adaptive AI interviews.")

    # ------------------------------------------------------------------
    # SLIDE 7: SYSTEM REQUIREMENTS (HARDWARE)
    # ------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    add_chrome(s7, 7, "System Requirements", "Section 05  •  Hardware Requirements",
               "Minimum and recommended hardware specifications to run AI-TPMS smoothly")

    hw_items = [
        ("PROCESSOR", "Intel Core i5 or Equivalent", "Recommended (multi-core CPU) for FastAPI server, OpenCV & local ML tasks.", C_INDIGO, C_INDIGO_LT),
        ("MEMORY (RAM)", "8 GB Min  |  16 GB Recommended", "Supports browser, Python backend, YOLOv8n & MediaPipe concurrently.", C_CYAN, C_CYAN_LT),
        ("WEBCAM", "HD Webcam (720p+)", "Required for live video preview, presence detection & 3D head pose analysis.", C_EMERALD, C_EMERALD_LT),
        ("AUDIO DEVICES", "Microphone & Speakers / Headphones", "Needed for Web Speech API voice input and AI interviewer TTS voice playback.", C_VIOLET, C_VIOLET_LT),
        ("STORAGE", "2 GB+ Free Disk Space", "Stores Python packages, SQLite database, YOLO/MediaPipe models & PDF reports.", C_AMBER, C_AMBER_LT),
        ("NETWORK", "Internet Connection (Optional)", "Required only when invoking cloud AI (Gemini LLM) & browser speech APIs.", C_CRIMSON, C_CRIMSON_LT),
    ]
    hcoords = [
        (0.65, 1.72), (4.76, 1.72), (8.87, 1.72),
        (0.65, 4.18), (4.76, 4.18), (8.87, 4.18),
    ]
    for (tag, val, desc, accent, lt_fill), (hx, hy) in zip(hw_items, hcoords):
        add_rect(s7, hx, hy, 3.81, 2.18, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.08)
        add_rect(s7, hx, hy, 3.81, 0.09, fill=accent)
        add_pill(s7, hx + 0.25, hy + 0.28, 1.75, 0.32, tag, fill=lt_fill, text_color=accent, size=8.6)
        add_text(s7, hx + 0.25, hy + 0.76, 3.30, 0.44, val, size=14.0, bold=True, color=C_NAVY, line_spacing=1.15)
        add_text(s7, hx + 0.25, hy + 1.28, 3.30, 0.72, desc, size=10.2, color=C_SLATE, line_spacing=1.22)

    add_notes(s7, "No dedicated GPU is strictly mandatory — the system runs smoothly on a standard Intel i5 laptop with 8–16 GB RAM, webcam, and microphone.")

    # ------------------------------------------------------------------
    # SLIDE 8: SOFTWARE REQUIREMENTS
    # ------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    add_chrome(s8, 8, "Software Requirements", "Section 05  •  Technology & Libraries Stack")

    sw_rows = [
        ("Python 3.13", "Core backend programming language and AI/ML processing"),
        ("FastAPI & Uvicorn", "High-performance REST API framework (59 endpoints) & ASGI web server"),
        ("HTML5, Tailwind CSS, JavaScript", "Responsive frontend portal, charts (Chart.js) & browser Web Speech API"),
        ("SQLite / MySQL 8.0+", "Relational database storage (MySQL production / SQLite auto fallback)"),
        ("SQLAlchemy 2.0", "ORM connecting Python models (29 tables) with the relational database"),
        ("PyJWT & Bcrypt", "Stateless JWT Bearer authentication tokens & salted password hashing"),
        ("Scikit-learn (TF-IDF)", "Text vectorization, cosine similarity & explainable NLP answer evaluation"),
        ("PyPDF & Regex", "PDF resume text extraction, section classification & skill parsing"),
        ("YOLOv8n, MediaPipe & OpenCV", "Person/phone detection, FaceMesh landmarks & 3D head pose (PnP)"),
        ("ReportLab", "Automated institutional PDF performance report generation"),
        ("Pytest & HTTPX", "Automated verification across 18 backend & AI test suites"),
        ("Google Gemini API (Optional)", "Primary LLM for adaptive probing, viva questions & mentor chatbot"),
    ]
    t8_shape = s8.shapes.add_table(len(sw_rows) + 1, 2, Inches(0.65), Inches(1.42), Inches(12.03), Inches(5.40))
    t8 = t8_shape.table
    t8.columns[0].width = Inches(3.85)
    t8.columns[1].width = Inches(8.18)

    style_cell(t8.cell(0, 0), "Software / Library", size=10.2, bold=True, color=C_WHITE, fill=C_NAVY, pad_tb=0.07)
    style_cell(t8.cell(0, 1), "Purpose in AI-TPMS", size=10.2, bold=True, color=C_WHITE, fill=C_NAVY, pad_tb=0.07)
    set_cell_borders(t8.cell(0, 0), "0F172A")
    set_cell_borders(t8.cell(0, 1), "0F172A")

    for ri, (sw, purp) in enumerate(sw_rows, start=1):
        bg = C_WHITE if ri % 2 == 1 else C_BG_ALT
        c0, c1 = t8.cell(ri, 0), t8.cell(ri, 1)
        style_cell(c0, sw, size=9.6, bold=True, color=C_INDIGO, fill=bg, pad_tb=0.04)
        style_cell(c1, purp, size=9.5, color=C_SLATE_DARK, fill=bg, pad_tb=0.04)
        set_cell_borders(c0, "CBD5E1")
        set_cell_borders(c1, "CBD5E1")

    add_notes(s8, "Updated software requirements table covering the complete actual stack used in our codebase, including MediaPipe, OpenCV, PyPDF, ReportLab, Pytest, and optional Gemini API integration.")

    # ------------------------------------------------------------------
    # SLIDE 9: METHODOLOGY (Crisp Vector 6-Step Diagram)
    # ------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    add_chrome(s9, 9, "Methodology", "Section 06  •  System Workflow",
               "End-to-end 6-stage AI-TPMS processing pipeline backed by centralized database persistence")

    # Top pill banner
    add_pill(s9, 4.10, 1.56, 5.13, 0.46, "AI-TPMS  6-STAGE METHODOLOGY",
             fill=C_NAVY, text_color=C_WHITE, size=11.0)

    stages = [
        ("1", "Student Registration\n& Authentication",
         "Students, trainers & admins register and log in securely using JWT-based RBAC authentication.",
         C_INDIGO_BRT, C_INDIGO_LT),
        ("2", "Resume Parsing\n& Skill Extraction",
         "PDF resumes are parsed to extract details, education, experience & skills using PyPDF and Regex.",
         C_EMERALD, C_EMERALD_LT),
        ("3", "Eligibility\nVerification",
         "CGPA, attendance %, branch, backlogs & skills are checked against job cutoffs via rule-based logic.",
         C_AMBER, C_AMBER_LT),
        ("4", "Assessments &\nMock Interviews",
         "Students take timed aptitude & technical tests plus adaptive AI-assisted mock interviews.",
         C_VIOLET, C_VIOLET_LT),
        ("5", "AI Performance\nAnalysis",
         "NLP evaluates answers (40/40/20), speech tracks WPM/fillers & YOLOv8n + MediaPipe monitor webcam.",
         C_ROSE, C_ROSE_LT),
        ("6", "Feedback & Report\nGeneration",
         "Students receive weak-area plans, mentor guidance & downloadable ReportLab PDF dossiers.",
         C_CYAN, C_CYAN_LT),
    ]
    for i, (num, stitle, sdesc, accent, bg) in enumerate(stages):
        sx = 0.55 + i * 2.08
        # Card
        add_rect(s9, sx, 2.38, 1.84, 3.05, fill=bg, line=accent, line_pt=1.2, rounded=True, radius=0.08)
        # Number circle overlapping top
        circ = add_oval(s9, sx + 0.66, 2.13, 0.52, 0.52, fill=accent, line=C_WHITE, line_pt=1.8)
        tf = circ.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = num; r.font.name = FONT_FAMILY; r.font.size = Pt(12.5); r.font.bold = True; r.font.color.rgb = C_WHITE

        # Stage header pill
        add_rect(s9, sx + 0.12, 2.78, 1.60, 0.68, fill=accent, rounded=True, radius=0.14)
        add_text(s9, sx + 0.15, 2.81, 1.54, 0.62, stitle, size=8.9, bold=True, color=C_WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.10)

        # Description
        add_text(s9, sx + 0.14, 3.60, 1.56, 1.66, sdesc, size=8.8, color=C_SLATE_DARK,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP, line_spacing=1.22)

        if i < 5:
            arr = s9.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(sx + 1.86), Inches(3.78), Inches(0.20), Inches(0.22))
            arr.fill.solid(); arr.fill.fore_color.rgb = accent; arr.line.fill.background()

    # Down arrows into Centralized DB bar
    for ax in (1.40, 11.80):
        da = s9.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(ax), Inches(5.48), Inches(0.24), Inches(0.32))
        da.fill.solid(); da.fill.fore_color.rgb = C_INDIGO_BRT; da.line.fill.background()

    # Bottom Centralized DB bar
    add_rect(s9, 1.10, 5.86, 11.13, 0.94, fill=C_INDIGO_LT, line=C_INDIGO_BD, line_pt=1.2, rounded=True, radius=0.10)
    add_rect(s9, 1.10, 5.86, 0.14, 0.94, fill=C_INDIGO)
    add_text(s9, 1.50, 5.99, 10.4, 0.34,
             "Centralized Relational Database & Performance Tracking  (SQLAlchemy 2.0  •  SQLite / MySQL)",
             size=13.0, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)
    add_text(s9, 1.50, 6.34, 10.4, 0.32,
             "29 Normalized Tables:  Student Records  •  Resumes & Skills  •  Assessments  •  Applications  •  Interviews, Speech & Vision  •  PDF Reports",
             size=9.8, color=C_SLATE, align=PP_ALIGN.CENTER)

    add_notes(s9, "Clean native vector recreation of the 6-stage AI-TPMS methodology diagram: Registration → Resume Parsing → Eligibility Verification → Assessments & Mock Interviews → AI Performance Analysis → Feedback & Report Generation, all persisted in a centralized 29-model database.")

    # ------------------------------------------------------------------
    # SLIDE 10: RESULT & DISCUSSION (RESULTS)
    # ------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    add_chrome(s10, 10, "Result & Discussion", "Section 07  •  Implemented Results",
               "Seven validated functional outcomes achieved in the working AI-TPMS prototype")

    results = [
        ("1", "Student Management", C_INDIGO,
         "Complete registration, login, JWT authentication, and RBAC portals for Admin, Trainer, and Student users."),
        ("2", "Resume Analysis", C_CYAN,
         "Extracts student details & technical skills from uploaded PDFs with ATS quality scoring and gap audit."),
        ("3", "Placement Eligibility", C_EMERALD,
         "Deterministically checks CGPA, attendance %, branch, backlogs & skills with transparent pass/fail reasons."),
        ("4", "Online Assessments", C_VIOLET,
         "Timed aptitude, technical MCQ & coding tests with instant auto-grading and score history tracking."),
        ("5", "AI Mock Interviews", C_AMBER,
         "Adaptive multi-turn interviews with resume-tailored questions, follow-up probing, personas & viva simulator."),
        ("6", "Performance Analysis", C_ROSE,
         "NLP (40/40/20 formula), speech fluency (WPM & fillers) & YOLOv8n/MediaPipe CV proctoring insights."),
        ("7", "Report Generation", C_CRIMSON,
         "Generates downloadable ReportLab PDF dossiers summarizing scores, interviews & training recommendations."),
    ]
    for i, (num, rt, rc, rd) in enumerate(results):
        col = i % 2
        row = i // 2
        rx = 0.65 + col * 6.12
        ry = 1.62 + row * 1.24
        rw = 5.91 if i < 6 else 12.03
        add_rect(s10, rx, ry, rw, 1.06, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s10, rx, ry, 0.10, 1.06, fill=rc)
        circ = add_oval(s10, rx + 0.24, ry + 0.30, 0.44, 0.44, fill=rc)
        tf = circ.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = num; r.font.name = FONT_FAMILY; r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = C_WHITE

        add_text(s10, rx + 0.84, ry + 0.16, rw - 1.05, 0.30, rt, size=12.4, bold=True, color=C_NAVY)
        add_text(s10, rx + 0.84, ry + 0.48, rw - 1.05, 0.50, rd, size=9.8, color=C_SLATE, line_spacing=1.18)

    # Bottom verification bar
    add_rect(s10, 0.65, 6.50, 12.03, 0.40, fill=C_EMERALD_LT, line=C_EMERALD, line_pt=0.8, rounded=True, radius=0.25)
    add_text(s10, 0.85, 6.53, 11.63, 0.34,
             "Bonus Implemented Modules:   AI Code Debugging Studio (/debugging)   •   AI Placement Mentor Chatbot (/chatbot)   •   18 Automated Pytest Suites",
             size=9.5, bold=True, color=C_EMERALD, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    add_notes(s10, "Walk through the 7 core results delivered by the working prototype, plus note the extra implemented modules (AI Code Debugging Studio & Mentor Chatbot) verified by 18 Pytest suites.")

    # ------------------------------------------------------------------
    # SLIDE 11: SYSTEM SCREENSHOTS / OUTPUT SCREENS (6 Placeholders)
    # ------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    add_chrome(s11, 11, "System Output Screenshots", "Section 07  •  Live Application Interface",
               "Replace each labeled placeholder box with your captured screenshot from http://127.0.0.1:8080/")

    shots = [
        ("1. AI-TPMS Login Portal", "1-click demo profiles & JWT login", C_NAVY),
        ("2. Executive Overview Dashboard", "Attendance, technical, interview & readiness cards", C_INDIGO),
        ("3. ATS Resume Quality Scorecard", "Section score, strengths & skill extraction", C_EMERALD),
        ("4. AI Mock Interview Setup", "Role selection, question count & hardware check", C_CYAN),
        ("5. Active AI Mock Interview Studio", "Live prompt, avatar, voice input & webcam feed", C_VIOLET),
        ("6. Interview History & PDF Dossiers", "Past sessions, scores & PDF export buttons", C_CRIMSON),
    ]
    for i, (st, sd, sc) in enumerate(shots):
        col = i % 3
        row = i // 3
        sx = 0.65 + col * 4.10
        sy = 1.62 + row * 2.66
        add_rect(s11, sx, sy, 3.83, 2.40, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s11, sx, sy, 3.83, 0.42, fill=sc)
        add_text(s11, sx + 0.14, sy + 0.05, 3.55, 0.32, st, size=9.8, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE)
        add_rect(s11, sx + 0.18, sy + 0.56, 3.47, 1.66, fill=C_BG_ALT, line=C_INDIGO_BD, line_pt=1.0, rounded=True, radius=0.05, dashed=True)
        add_text(s11, sx + 0.28, sy + 1.05, 3.27, 0.32, "Paste Screenshot Here", size=11.0, bold=True, color=C_INDIGO, align=PP_ALIGN.CENTER)
        add_text(s11, sx + 0.28, sy + 1.38, 3.27, 0.42, sd, size=8.6, color=C_MUTED, align=PP_ALIGN.CENTER)

    add_notes(s11, "Paste your 6 existing live UI screenshots from Slide 11 of your original deck directly into these 6 labeled slots for a clean, uniform presentation layout.")

    # ------------------------------------------------------------------
    # SLIDE 12: DISCUSSION
    # ------------------------------------------------------------------
    s12 = prs.slides.add_slide(blank)
    add_chrome(s12, 12, "Discussion", "Section 07  •  Key Observations & Trade-Offs")

    # Left: Main discussion narrative card
    add_rect(s12, 0.65, 1.56, 7.20, 5.10, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s12, 0.65, 1.56, 0.12, 5.10, fill=C_INDIGO)
    add_text(s12, 0.98, 1.82, 6.55, 0.36, "Analytical Discussion", size=15.0, bold=True, color=C_NAVY)

    disc_paras = [
        "The AI-TPMS platform successfully integrates multiple training, evaluation, and placement activities into a single cohesive application, reducing reliance on disconnected spreadsheets and manual coordination.",
        "Automated rule-based eligibility verification improves institutional transparency by clearly reporting pass/fail criteria (CGPA, attendance, branch, backlogs, and skills) without opaque black-box rejection.",
        "Combining deterministic logic with machine learning (TF-IDF similarity), computer vision (YOLOv8n + MediaPipe), speech fluency analysis, and optional generative AI (Gemini LLM) makes the system valuable for both students and placement administrators.",
        "However, the accuracy of automated interview feedback, speech transcription, and webcam posture monitoring depends significantly on input quality—such as lighting, camera resolution, microphone clarity, and resume formatting—reinforcing the role of human mentors in final recruitment decisions.",
    ]
    tb = s12.shapes.add_textbox(Inches(0.98), Inches(2.30), Inches(6.55), Inches(4.10))
    tf = tb.text_frame; tf.word_wrap = True
    for i, dp in enumerate(disc_paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(12)
        p.line_spacing = 1.28
        r = p.add_run(); r.text = dp; r.font.name = FONT_FAMILY; r.font.size = Pt(11.0); r.font.color.rgb = C_SLATE_DARK

    # Right: Strengths vs Considerations cards
    add_rect(s12, 8.15, 1.56, 4.53, 2.42, fill=C_EMERALD_LT, line=C_EMERALD, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s12, 8.42, 1.78, 4.0, 0.30, "KEY STRENGTHS", size=10.5, bold=True, color=C_EMERALD)
    add_bullets(s12, 8.42, 2.16, 4.0, 1.65, [
        "Explainable, auditable scoring (no black box)",
        "3-tier fallback works offline without GPU",
        "Observable CV signals — ethical IEEE stance",
        "End-to-end persistence & PDF reporting",
    ], size=10.0, bullet_color=C_EMERALD, space_after=8, bullet_char="✔ ")

    add_rect(s12, 8.15, 4.24, 4.53, 2.42, fill=C_AMBER_LT, line=C_AMBER, line_pt=1.0, rounded=True, radius=0.06)
    add_text(s12, 8.42, 4.46, 4.0, 0.30, "PRACTICAL CONSIDERATIONS", size=10.5, bold=True, color=C_AMBER)
    add_bullets(s12, 8.42, 4.84, 4.0, 1.65, [
        "Audio clarity & accents affect STT accuracy",
        "Lighting & angle impact webcam pose checks",
        "Complex multi-column PDFs reduce parse quality",
        "Supports—not replaces—human hiring judgment",
    ], size=10.0, bullet_color=C_AMBER, space_after=8, bullet_char="⚠ ")

    add_notes(s12, "Summarize the balance achieved between deterministic transparency and AI automation, while candidly acknowledging real-world input quality factors.")

    # ------------------------------------------------------------------
    # SLIDE 13: APPLICATION
    # ------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    add_chrome(s13, 13, "Application", "Section 08  •  Real-World Use Cases",
               "Seven institutional and career-readiness domains served by AI-TPMS")

    apps = [
        ("1", "Educational Institutions", C_INDIGO,
         "Centralizes student training, batch attendance, assessments & placement activities for colleges."),
        ("2", "Placement Departments", C_CYAN,
         "Supports company onboarding, job drives, automated eligibility verification & round tracking."),
        ("3", "Student Career Development", C_EMERALD,
         "Helps students uncover strengths and weak areas through assessments & composite analytics."),
        ("4", "Resume Screening", C_VIOLET,
         "Extracts technical skills and evaluates ATS resume quality to support initial candidate screening."),
        ("5", "Interview Preparation", C_AMBER,
         "Delivers AI-assisted technical, HR & project-defense viva mock interviews for readiness."),
        ("6", "Faculty Training", C_ROSE,
         "Enables trainers to monitor performance metrics and identify students needing extra coaching."),
        ("7", "Placement Reporting", C_CRIMSON,
         "Generates student performance dossiers and institutional placement summary reports."),
    ]
    for i, (num, at, ac, ad) in enumerate(apps):
        if i < 6:
            col = i % 3
            row = i // 3
            ax = 0.65 + col * 4.10
            ay = 1.68 + row * 1.98
            aw = 3.83
            ah = 1.72
        else:
            ax, ay, aw, ah = 0.65, 5.66, 12.03, 1.08
        add_rect(s13, ax, ay, aw, ah, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s13, ax, ay, 0.10, ah, fill=ac)
        add_pill(s13, ax + 0.24, ay + 0.22, 0.44, 0.32, num, fill=C_BG_ALT, text_color=ac, size=10.0)
        add_text(s13, ax + 0.80, ay + 0.22, aw - 1.02, 0.32, at, size=12.0, bold=True, color=C_NAVY)
        if i < 6:
            add_text(s13, ax + 0.24, ay + 0.68, aw - 0.48, 0.86, ad, size=10.0, color=C_SLATE, line_spacing=1.22)
        else:
            add_text(s13, ax + 0.80, ay + 0.56, aw - 1.10, 0.36, ad, size=10.6, color=C_SLATE)

    add_notes(s13, "Cover the 7 key real-world applications of AI-TPMS across colleges, placement cells, students, and faculty mentors.")

    # ------------------------------------------------------------------
    # SLIDE 14: LIMITATIONS
    # ------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    add_chrome(s14, 14, "Limitations", "Section 09  •  Current Constraints",
               "Known technical and operational boundaries requiring careful consideration")

    lims = [
        ("1", "Internet Dependency", "Certain cloud AI features (Gemini LLM, browser speech recognition) require active internet and API availability."),
        ("2", "AI Evaluation Accuracy", "Automated feedback and TF-IDF similarity scores approximate—but do not fully capture—deep conceptual understanding."),
        ("3", "Speech Recognition Issues", "Background noise, microphone quality, pronunciation & diverse accents can affect transcription and WPM accuracy."),
        ("4", "Computer Vision Limitations", "Webcam monitoring may trigger false positives due to poor lighting, low camera quality, or natural head movements."),
        ("5", "Resume Format Dependency", "PDF parsing accuracy varies with complex layouts, multi-column designs, graphics, or scanned image PDFs."),
        ("6", "Limited Customization", "Evaluation weights, cutoffs & recommendation rules may need tuning for different colleges, branches & companies."),
        ("7", "Human Verification Needed", "Final recruitment decisions and high-stakes student assessments should always involve human faculty supervision."),
    ]
    for i, (num, lt, ld) in enumerate(lims):
        ly = 1.56 + i * 0.76
        add_rect(s14, 0.65, ly, 12.03, 0.64, fill=C_WHITE, line=C_BORDER, line_pt=0.9, rounded=True, radius=0.08)
        add_rect(s14, 0.65, ly, 0.10, 0.64, fill=C_AMBER)
        add_pill(s14, 0.90, ly + 0.16, 0.42, 0.32, num, fill=C_AMBER_LT, text_color=C_AMBER, size=9.8)
        add_text(s14, 1.48, ly + 0.14, 3.05, 0.36, lt, size=11.4, bold=True, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE)
        add_text(s14, 4.62, ly + 0.08, 7.82, 0.48, ld, size=10.0, color=C_SLATE, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.15)

    add_notes(s14, "Present these 7 limitations honestly—evaluators appreciate realistic engineering awareness and knowing that AI assists rather than replaces human decision-makers.")

    # ------------------------------------------------------------------
    # SLIDE 15: FUTURE ENHANCEMENT
    # ------------------------------------------------------------------
    s15 = prs.slides.add_slide(blank)
    add_chrome(s15, 15, "Future Enhancement", "Section 10  •  Roadmap & Scalability",
               "Planned upgrades to extend accuracy, accessibility, and institutional adoption")

    futs = [
        ("01", "Advanced AI Recommendations", C_INDIGO,
         "Introduce deeper personalized learning paths driven by individual performance trends and topic-level skill gaps."),
        ("02", "Improved Interview Evaluation", C_CYAN,
         "Upgrade semantic answer evaluation with transformer embeddings and server-side Whisper STT for exact speech analysis."),
        ("03", "Multilingual Support", C_EMERALD,
         "Add regional language support for practice interviews and mentor guidance to improve accessibility for all students."),
        ("04", "Advanced Analytics Dashboard", C_VIOLET,
         "Deliver department-wise placement trends, cohort comparisons, salary analytics & predictive readiness metrics."),
        ("05", "College ERP & LMS Integration", C_AMBER,
         "Connect seamlessly with existing campus ERP/LMS systems, live coding sandboxes & automated email/SMS alerts."),
        ("06", "Enhanced Proctoring & Deployment", C_CRIMSON,
         "Improve low-light webcam pose detection and deploy via Docker, managed MySQL & HTTPS for universal browser access."),
    ]
    fcoords = [
        (0.65, 1.72), (4.76, 1.72), (8.87, 1.72),
        (0.65, 4.18), (4.76, 4.18), (8.87, 4.18),
    ]
    for (num, ft, fc, fd), (fx, fy) in zip(futs, fcoords):
        add_rect(s15, fx, fy, 3.81, 2.20, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s15, fx, fy, 3.81, 0.09, fill=fc)
        circ = add_oval(s15, fx + 0.24, fy + 0.28, 0.50, 0.50, fill=fc)
        tf = circ.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = num; r.font.name = FONT_FAMILY; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = C_WHITE
        add_text(s15, fx + 0.24, fy + 0.92, 3.32, 0.36, ft, size=12.6, bold=True, color=C_NAVY)
        add_text(s15, fx + 0.24, fy + 1.32, 3.32, 0.74, fd, size=10.0, color=C_SLATE, line_spacing=1.22)

    add_notes(s15, "Highlight how these 6 roadmap items directly address the limitations on the previous slide—especially Whisper STT, multilingual support, ERP/LMS integration, and HTTPS Docker deployment.")

    # ------------------------------------------------------------------
    # SLIDE 16: CONCLUSION
    # ------------------------------------------------------------------
    s16 = prs.slides.add_slide(blank)
    add_chrome(s16, 16, "Conclusion", "Section 11  •  Summary")

    add_rect(s16, 0.65, 1.56, 12.03, 3.25, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
    add_rect(s16, 0.65, 1.56, 0.12, 3.25, fill=C_EMERALD)

    conc_paras = [
        "The AI-Powered Training and Placement Management System (AI-TPMS) provides an integrated, secure, and transparent platform for managing institutional training and placement activities.",
        "It successfully combines student management, PDF resume parsing, deterministic placement eligibility verification, aptitude and technical assessments, adaptive AI-assisted mock interviews, and automated PDF performance reporting.",
        "By bringing together rule-based logic, Natural Language Processing, Speech Fluency Analysis, and Computer Vision, AI-TPMS reduces manual effort, improves transparency, and equips students with actionable feedback to succeed in campus placement opportunities.",
    ]
    tb = s16.shapes.add_textbox(Inches(1.05), Inches(1.88), Inches(11.25), Inches(2.65))
    tf = tb.text_frame; tf.word_wrap = True
    for i, cp in enumerate(conc_paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(14)
        p.line_spacing = 1.34
        r = p.add_run(); r.text = cp; r.font.name = FONT_FAMILY; r.font.size = Pt(13.0); r.font.color.rgb = C_SLATE_DARK

    # Bottom outcome summary cards
    outs = [
        ("Unified ERP", "Admin, Trainer & Student\nrole-based workflows", C_INDIGO, C_INDIGO_LT),
        ("Explainable AI", "NLP (40/40/20), WPM/fillers\n& observable CV metrics", C_EMERALD, C_EMERALD_LT),
        ("Reliable Architecture", "3-tier fallback + 29 ORM\nmodels & 59 REST APIs", C_CYAN, C_CYAN_LT),
        ("Verified Quality", "18 automated Pytest suites\n& ReportLab PDF dossiers", C_CRIMSON, C_CRIMSON_LT),
    ]
    for i, (ot, od, oc, obg) in enumerate(outs):
        ox = 0.65 + i * 3.06
        add_rect(s16, ox, 5.14, 2.86, 1.54, fill=obg, line=oc, line_pt=1.0, rounded=True, radius=0.08)
        add_text(s16, ox + 0.22, 5.36, 2.42, 0.34, ot, size=13.0, bold=True, color=oc, align=PP_ALIGN.CENTER)
        add_text(s16, ox + 0.22, 5.78, 2.42, 0.68, od, size=10.2, color=C_SLATE_DARK, align=PP_ALIGN.CENTER, line_spacing=1.24)

    add_notes(s16, "Wrap up the presentation clearly: AI-TPMS replaces fragmented placement processes with one transparent, explainable, and thoroughly tested platform.")

    # ------------------------------------------------------------------
    # SLIDE 17: REFERENCE
    # ------------------------------------------------------------------
    s17 = prs.slides.add_slide(blank)
    add_chrome(s17, 17, "Reference", "Section 12  •  Academic Citations")

    refs = [
        ("[1]", "Prof. Balasaheb Jadhav, Pranamya Vemula, Avadhut Sawant, Abhijeet Waikar, Arnav Shah, Srushti Yadav. "
                "“A Comprehensive Study and Implementation of the Mock Interview Simulator with AI and Pose-Based Interaction.” "
                "IEEE Xplore — https://ieeexplore.ieee.org"),
        ("[2]", "Abinav Dayal, Jayasri Angara, Ranbir Sinha, Sumit Gupta, Ravi Shankar Saripalle, Sreenu Ponnada. "
                "“AI-Driven Mock Interviews: A Catalyst for Enhanced Interview Performance.” "
                "JEET, 2025 — https://doi.org/10.16920/jeet/2025/v39i1/25114"),
        ("[3]", "Kalyani P. Karule, Saloni Mankar, Sanskruti Shahane, Mithilesh Dafare, Gaurav Naik, Vikash Meshram. "
                "“Multimodal AI Mock Interview Coach with Real-Time Feedback.” "
                "IEEE Xplore — https://ieeexplore.ieee.org"),
        ("[4]", "Snehal Rajbhar, Siddhi Shelke, Ayush Singh, Yash Singh, Dr. Pravin Shinde. "
                "“AIced-Prep: AI Based Mock Interview Evaluator.” "
                "IEEE Xplore — https://ieeexplore.ieee.org"),
        ("[5]", "Ramesh Sunder Nayak, Darshan, H. Manoj T. Gadiyar, Nishan, Aniketh K, Varshith B A. "
                "“AI TalentSuite – Resume Enhancement, Interview Preparing and Exam Monitoring System.”"),
    ]
    for i, (tag, ref_text) in enumerate(refs):
        ry = 1.56 + i * 1.04
        add_rect(s17, 0.65, ry, 12.03, 0.88, fill=C_WHITE, line=C_BORDER, line_pt=1.0, rounded=True, radius=0.06)
        add_rect(s17, 0.65, ry, 0.10, 0.88, fill=C_INDIGO)
        add_pill(s17, 0.90, ry + 0.25, 0.56, 0.36, tag, fill=C_INDIGO_LT, text_color=C_INDIGO, size=10.2)
        add_text(s17, 1.62, ry + 0.12, 10.80, 0.66, ref_text, size=10.6, color=C_SLATE_DARK,
                 valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)

    add_notes(s17, "Five primary IEEE/JEET references used in our project study. Note: Fixed the broken DOI link spacing from the original draft.")

    # ------------------------------------------------------------------
    # SLIDE 18: THANK YOU!
    # ------------------------------------------------------------------
    s18 = prs.slides.add_slide(blank)
    set_slide_bg(s18, C_NAVY)
    add_rect(s18, 0, 0, 13.333, 0.12, fill=C_CRIMSON)
    add_rect(s18, 0, 0.12, 13.333, 0.05, fill=C_CYAN_BRT)
    add_rect(s18, 0, 7.33, 13.333, 0.17, fill=C_CRIMSON)

    # Subtle decorative rings
    add_oval(s18, -1.2, 4.6, 4.2, 4.2, fill=RGBColor(0x16, 0x22, 0x38), line=C_INDIGO_BRT, line_pt=1.0)
    add_oval(s18, 10.5, -1.3, 4.0, 4.0, fill=RGBColor(0x16, 0x22, 0x38), line=C_CYAN_BRT, line_pt=1.0)

    add_text(s18, 1.0, 1.65, 11.33, 1.15, "Thank You!",
             size=58, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_rect(s18, 5.45, 2.95, 2.43, 0.07, fill=C_CYAN_BRT)
    add_text(s18, 1.0, 3.22, 11.33, 0.48, "Questions & Discussion",
             size=22, bold=False, color=RGBColor(0xC7, 0xD2, 0xFE), align=PP_ALIGN.CENTER)

    # Project & Team credit card
    add_rect(s18, 2.30, 4.28, 8.73, 2.15, fill=C_NAVY_CARD, line=RGBColor(0x33, 0x41, 0x55), line_pt=1.0, rounded=True, radius=0.08)
    add_text(s18, 2.55, 4.48, 8.23, 0.34,
             "AI-Powered Training and Placement Management System (AI-TPMS)",
             size=13.5, bold=True, color=C_EMERALD_BRT, align=PP_ALIGN.CENTER)
    add_text(s18, 2.55, 4.86, 8.23, 0.30,
             "Department of Computer Science and Engineering  •  KNS Institute of Technology",
             size=10.8, color=RGBColor(0xCB, 0xD5, 0xE1), align=PP_ALIGN.CENTER)
    add_rect(s18, 3.10, 5.26, 7.13, 0.012, fill=RGBColor(0x33, 0x41, 0x55))
    add_text(s18, 2.55, 5.42, 8.23, 0.34,
             "Prashant (1KN23CS069)   •   Shrishail (1KN23CS085)   •   V M Bharath Kumar (1KN23CS103)   •   Venkatesh (1KN23CS106)",
             size=10.0, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_text(s18, 2.55, 5.84, 8.23, 0.30,
             "Guided by: Mrs. Padmini, Associate Professor, Dept. of CSE, KNSIT",
             size=10.0, color=C_CYAN_BRT, align=PP_ALIGN.CENTER)

    add_notes(s18, "Thank the panel, faculty guide Mrs. Padmini, and audience for their time, and invite questions.")

    prs.save(output_path)
    print(f"Successfully generated: {output_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    out_file = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "AITPMS_KNSIT_Presentation.pptx",
    )
    build_knsit_ppt(out_file)
