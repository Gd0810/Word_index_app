from docx import Document
from docx.oxml.ns import qn
from lxml import etree
import zipfile
import re


HEADING_STYLES = {
    "heading 1": 1,
    "heading 2": 2,
    "heading 3": 3,
    "heading 4": 4,
    "heading 5": 5,
    "heading 6": 6,
}


def get_heading_level(paragraph):
    """Detect heading level from paragraph style."""
    style_name = paragraph.style.name.lower().strip()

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

    return None


def get_real_page_numbers(docx_path):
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
    para_page_map = {}
    para_index = 0

    def walk_para_children(para_element):
        """Walk inside a paragraph to find page-break signals."""
        nonlocal page
        for child in para_element.iter():
            local = etree.QName(child.tag).localname if child.tag else ""
            if local == "lastRenderedPageBreak":
                page += 1
            elif local == "br":
                br_type = child.get(f"{{{ns}}}type", "")
                if br_type == "page":
                    page += 1

    if body is not None:
        for element in body:
            local = etree.QName(element.tag).localname if element.tag else ""
            if local == "p":
                # Record page BEFORE scanning for breaks inside this paragraph
                # (breaks at start of paragraph belong to the NEXT page)
                recorded_page = page
                walk_para_children(element)
                para_page_map[para_index] = recorded_page
                para_index += 1
            elif local == "tbl":
                # Tables contain rows > cells > paragraphs
                for row in element.iter(f"{{{ns}}}tr"):
                    for cell in row.iter(f"{{{ns}}}tc"):
                        for p in cell.findall(f"{{{ns}}}p"):
                            recorded_page = page
                            walk_para_children(p)
                            para_page_map[para_index] = recorded_page
                            para_index += 1

    return para_page_map


def extract_headings(docx_path):
    """
    Extract all headings from a .docx file with REAL page numbers.
    Returns list of dicts: {level, text, page}
    Text is taken exactly as written — no numbering added.
    """
    doc = Document(docx_path)
    para_page_map = get_real_page_numbers(docx_path)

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
