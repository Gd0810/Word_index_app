import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os, sys

# ── Try to register Times New Roman for PDF ──
# ReportLab ships "Times-Roman" / "Times-Bold" as built-in Type1 fonts
TNR        = "Times-Roman"
TNR_BOLD   = "Times-Bold"
TNR_ITALIC = "Times-Italic"

BLACK = colors.black


# ─────────────────────────────────────────────
#  DOCX Generator
# ─────────────────────────────────────────────

def add_tab_stop(paragraph, position_inches, alignment="right", leader="dot"):
    pPr = paragraph._p.get_or_add_pPr()
    tabs_el = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), alignment)
    tab.set(qn("w:leader"), leader)
    tab.set(qn("w:pos"), str(int(position_inches * 1440)))
    tabs_el.append(tab)
    pPr.append(tabs_el)


def set_paragraph_spacing(paragraph, before=0, after=0):
    pPr = paragraph._p.get_or_add_pPr()
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), str(before))
    spacing.set(qn("w:after"), str(after))
    pPr.append(spacing)


def set_font(run, size_pt, bold=False, italic=False):
    """Apply Times New Roman, black, to a run."""
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    # Force font in rPr XML so it overrides theme fonts
    rPr = run._r.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"),    "Times New Roman")
    rFonts.set(qn("w:hAnsi"),   "Times New Roman")
    rFonts.set(qn("w:cs"),      "Times New Roman")
    rFonts.set(qn("w:eastAsia"),"Times New Roman")
    rPr.insert(0, rFonts)


def generate_index_docx(headings, output_path, title="Table of Contents"):
    doc = Document()

    # Page setup
    section = doc.sections[0]
    section.page_width  = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin  = Inches(1.2)
    section.right_margin = Inches(1.2)
    section.top_margin   = Inches(1.2)
    section.bottom_margin= Inches(1.0)

    content_width_inches = 8.5 - 1.2 - 1.2   # 6.1 inches
    tab_position = content_width_inches

    # ── Title ──
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(title_para, before=0, after=280)
    title_run = title_para.add_run(title)
    set_font(title_run, size_pt=16, bold=True)

    # ── Divider (thin black line) ──
    div_para = doc.add_paragraph()
    set_paragraph_spacing(div_para, before=0, after=220)
    pPr = div_para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"),   "single")
    bottom.set(qn("w:sz"),    "8")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    pPr.append(pBdr)

    # ── Heading rows ──
    for h in headings:
        level       = h["level"]
        text        = h["text"]
        page        = h["page"]

        para = doc.add_paragraph()
        add_tab_stop(para, tab_position, alignment="right", leader="dot")

        # Left indent per heading level
        left_dxa = int((level - 1) * 0.35 * 1440)
        pPr = para._p.get_or_add_pPr()
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), str(left_dxa))
        pPr.append(ind)

        if level == 1:
            set_paragraph_spacing(para, before=180, after=60)
        elif level == 2:
            set_paragraph_spacing(para, before=60,  after=40)
        else:
            set_paragraph_spacing(para, before=30,  after=30)

        # Heading text
        size = 12 if level == 1 else 11 if level == 2 else max(10, 11 - (level - 2))
        bold = (level == 1)
        run = para.add_run(text)
        set_font(run, size_pt=size, bold=bold)

        # Tab + page number
        tab_run = para.add_run("\t" + str(page))
        set_font(tab_run, size_pt=size, bold=bold)

    doc.save(output_path)


# ─────────────────────────────────────────────
#  PDF Generator
# ─────────────────────────────────────────────

def generate_index_pdf(headings, output_path, title="Table of Contents"):
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=3 * cm,
        rightMargin=3 * cm,
        topMargin=3 * cm,
        bottomMargin=2.5 * cm,
    )

    content_width = A4[0] - 6 * cm
    styles = getSampleStyleSheet()
    story  = []

    # ── Title ──
    title_style = ParagraphStyle(
        "IndexTitle",
        parent=styles["Normal"],
        fontSize=18,
        fontName=TNR_BOLD,
        textColor=BLACK,
        alignment=TA_CENTER,
        spaceAfter=4,
    )
    story.append(Paragraph(title, title_style))
    story.append(Spacer(1, 0.15 * cm))

    # Thin black line
    from reportlab.platypus import HRFlowable
    story.append(HRFlowable(width="100%", thickness=1, color=BLACK, spaceAfter=10))
    story.append(Spacer(1, 0.25 * cm))

    # ── Per-level styles (all Times New Roman, all black) ──
    level_styles = {}
    for lvl in range(1, 7):
        indent   = (lvl - 1) * 0.55 * cm
        font_size = max(10, 12 - (lvl - 1))
        bold      = (lvl == 1)

        level_styles[lvl] = ParagraphStyle(
            f"TOCLevel{lvl}",
            parent=styles["Normal"],
            fontSize=font_size,
            fontName=TNR_BOLD if bold else TNR,
            textColor=BLACK,
            leftIndent=indent,
            spaceBefore=8 if lvl == 1 else 3,
            spaceAfter=3  if lvl == 1 else 2,
            leading=15    if lvl == 1 else 13,
        )

    # ── Rows ──
    for h in headings:
        level = h["level"]
        text  = h["text"]
        page  = str(h["page"])

        size  = max(10, 12 - (level - 1))
        font  = TNR_BOLD if level == 1 else TNR

        # Estimate dot count to fill the line
        indent_cm  = (level - 1) * 0.55
        avail_pts  = content_width - (indent_cm * 28.35)   # 1 cm ≈ 28.35 pts
        char_w     = size * 0.50                            # rough char width in pts
        used       = (len(text) + len(page) + 2) * char_w
        dot_count  = max(4, int((avail_pts - used) / (size * 0.38)))
        dots       = " " + ("." * dot_count) + " "

        line = (
            f'<font name="{font}" size="{size}">'
            f'{text}{dots}{page}'
            f'</font>'
        )
        story.append(Paragraph(line, level_styles[level]))

    doc.build(story)
