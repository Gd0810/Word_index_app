from docx import Document
from docx.oxml.ns import qn
from lxml import etree
import zipfile
import re
from typing import Dict, List
import os


HEADING_STYLES = {
    "heading 1": 1,
    "heading 2": 2,
    "heading 3": 3,
    "heading 4": 4,
    "heading 5": 5,
    "heading 6": 6,
}

HEADING_NUMBER_RE = re.compile(r"^\d+(\.\d+)+[\)\.]?\s+\S+")
MAIN_OR_SUB_HEADING_RE = re.compile(r"^\d+(\.\d+)?[\)\.]?\s+\S+")


def get_heading_level(paragraph):
    """Detect heading level from paragraph style."""
    style_name = (paragraph.style.name or "").lower().strip()

    if style_name in HEADING_STYLES:
        return HEADING_STYLES[style_name]

    for key, level in HEADING_STYLES.items():
        if key in style_name:
            return level

    # Check outline level in XML
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        outlineLvl = pPr.find(qn("w:outlineLvl"))
        if outlineLvl is not None:
            val = outlineLvl.get(qn("w:val"))
            if val is not None:
                return int(val) + 1

    # Fallback: infer level from numbering pattern like "1.2.3 Title"
    text = paragraph.text.strip()
    if HEADING_NUMBER_RE.match(text):
        level = text.split()[0].strip(").")
        return max(1, min(level.count(".") + 1, 6))

    return None


def get_real_page_numbers(docx_path: str, doc: Document) -> Dict[int, int]:
    """
    Extract real page numbers by scanning the raw document XML for
    page break markers and mapping each paragraph index to its page.

    Strategy:
      - Walk every <w:p> in document order
      - Track page number by counting:
          * <w:lastRenderedPageBreak>  – Word's own rendered-page markers
          * <w:br w:type="page">       – explicit hard page breaks
      - Return dict {paragraph_index: page_number}
    """
    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    with zipfile.ZipFile(docx_path, "r") as z:
        xml_bytes = z.read("word/document.xml")

    root = etree.fromstring(xml_bytes)
    body = root.find(f"{{{ns}}}body")

    page = 1
    raw_pages: List[int] = []

    def assign_page_and_walk_breaks(para_element) -> int:
        """
        Return page for this paragraph, handling page breaks at paragraph start
        as belonging to this paragraph's page.
        """
        nonlocal page
        recorded_page = page
        seen_text = False

        for child in para_element.iter():
            local = etree.QName(child.tag).localname if child.tag else ""

            if local == "t" and (child.text or "").strip():
                seen_text = True

            if local == "lastRenderedPageBreak":
                if not seen_text:
                    recorded_page += 1
                page += 1
            elif local == "br" and child.get(f"{{{ns}}}type", "") == "page":
                if not seen_text:
                    recorded_page += 1
                page += 1

        return recorded_page

    if body is not None:
        for element in body:
            local = etree.QName(element.tag).localname if element.tag else ""
            if local == "p":
                raw_pages.append(assign_page_and_walk_breaks(element))

    # `doc.paragraphs` includes body paragraphs in order (no table cell paragraphs).
    # We only mapped body-level <w:p>, so indexes align directly.
    para_page_map: Dict[int, int] = {}
    for i, _ in enumerate(doc.paragraphs):
        para_page_map[i] = raw_pages[i] if i < len(raw_pages) else (raw_pages[-1] if raw_pages else 1)

    return para_page_map


def extract_headings(docx_path):
    """
    Extract all headings from a .docx file with REAL page numbers.
    Returns list of dicts: {level, text, page}
    Text is taken exactly as written — no numbering added.
    """
    # Prefer Word COM on Windows for exact rendered page numbers.
    exact = extract_headings_via_word(docx_path)
    if exact:
        return [h for h in exact if should_keep_heading(h)]

    doc = Document(docx_path)
    para_page_map = get_real_page_numbers(docx_path, doc)

    headings = []
    for i, para in enumerate(doc.paragraphs):
        level = get_heading_level(para)
        if level is None:
            continue
        text = para.text.strip()
        if not text:
            continue

        page = para_page_map.get(i, 1)

        headings.append({
            "level": level,
            "text": text,
            "page": page,
        })

    return [h for h in headings if should_keep_heading(h)]


def should_keep_heading(heading: dict) -> bool:
    # Always keep true top-level headings detected from document styles.
    if int(heading.get("level", 99)) == 1:
        return True
    return is_main_or_sub_heading(heading.get("text", ""))


def is_main_or_sub_heading(text: str) -> bool:
    """
    Keep only main and first-level sub headings:
      - 7 Topic
      - 7. Topic
      - 7.1 Topic
    Exclude list/code lines like:
      - 1. from django import forms
      - 7.1.1 Deep Topic
    """
    text = (text or "").strip()
    if not MAIN_OR_SUB_HEADING_RE.match(text):
        return False

    number_token = text.split()[0].strip(").")
    dot_count = number_token.count(".")
    return dot_count <= 1


def extract_headings_via_word(docx_path):
    """
    Extract headings with exact page numbers from Microsoft Word's layout engine.
    Returns [] if Word automation is unavailable.
    """
    try:
        import win32com.client  # type: ignore
    except Exception:
        return []

    # WdInformation constant
    WD_ACTIVE_END_ADJUSTED_PAGE_NUMBER = 1

    app = None
    doc = None
    headings = []
    try:
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0

        abs_path = os.path.abspath(docx_path)
        doc = app.Documents.Open(abs_path, ReadOnly=True)

        for para in doc.Paragraphs:
            text = (para.Range.Text or "").replace("\r", "").strip()
            if not text:
                continue

            style_name = ""
            try:
                style_name = str(para.Range.Style.NameLocal or "").lower().strip()
            except Exception:
                pass

            level = None
            if style_name in HEADING_STYLES:
                level = HEADING_STYLES[style_name]
            elif style_name:
                for key, lvl in HEADING_STYLES.items():
                    if key in style_name:
                        level = lvl
                        break

            if level is None and HEADING_NUMBER_RE.match(text):
                number_token = text.split()[0].strip(").")
                level = max(1, min(number_token.count(".") + 1, 6))

            if level is None:
                continue

            page = int(para.Range.Information(WD_ACTIVE_END_ADJUSTED_PAGE_NUMBER))
            headings.append({"level": level, "text": text, "page": page})

        return headings
    except Exception:
        return []
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
