from docx import Document
from docx.oxml.ns import qn
from lxml import etree
import zipfile
import re
from typing import Dict, List


HEADING_STYLES = {
    "heading 1": 1,
    "heading 2": 2,
    "heading 3": 3,
    "heading 4": 4,
    "heading 5": 5,
    "heading 6": 6,
}

HEADING_NUMBER_RE = re.compile(r"^\d+(\.\d+)*[\)\.]?\s+\S+")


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

    def walk_para_children(para_element):
        """Count page breaks in a paragraph in document order."""
        nonlocal page
        for child in para_element.iter():
            local = etree.QName(child.tag).localname if child.tag else ""
            if local == "lastRenderedPageBreak":
                page += 1
            elif local == "br" and child.get(f"{{{ns}}}type", "") == "page":
                page += 1

    if body is not None:
        for element in body:
            local = etree.QName(element.tag).localname if element.tag else ""
            if local == "p":
                raw_pages.append(page)
                walk_para_children(element)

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

    return headings
