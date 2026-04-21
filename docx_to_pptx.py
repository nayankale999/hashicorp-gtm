#!/usr/bin/env python3
"""
docx_to_pptx.py - Convert a Word document to a PowerPoint presentation.

Usage:
    python3 docx_to_pptx.py input.docx [output.pptx]

Slide structure is auto-detected from heading styles:
    - Heading 1 → New slide (title)
    - Heading 2 → Sub-heading bullet or new slide if no H1 precedes it
    - Heading 3 → Bold bullet point
    - Normal text → Bullet point on current slide
    - Tables      → "[Table]" placeholder note
"""

import sys
import os
from docx import Document
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN


# ---------------------------------------------------------------------------
# Layout indices in the default pptx theme
# ---------------------------------------------------------------------------
LAYOUT_TITLE_SLIDE = 0        # Big title + subtitle
LAYOUT_TITLE_AND_CONTENT = 1  # Title + content body
LAYOUT_SECTION_HEADER = 2     # Section divider


def get_paragraph_style(para):
    """Return a normalised style name, e.g. 'Heading 1', 'Normal'."""
    if para.style and para.style.name:
        return para.style.name
    return "Normal"


def is_table_element(element):
    """Check whether an XML element is a table (w:tbl)."""
    return element.tag == qn("w:tbl")


def extract_table_text(tbl_element):
    """Extract all text from a table element, joined by ' | '."""
    from docx.table import Table
    from docx.oxml import OxmlElement
    rows = []
    for row in tbl_element.findall(f".//{qn('w:tr')}"):
        cells = []
        for cell in row.findall(f".//{qn('w:tc')}"):
            text = "".join(p.text or "" for p in cell.iter() if hasattr(p, "text"))
            cells.append(text.strip())
        rows.append(" | ".join(cells))
    return "\n".join(rows)


def parse_docx(docx_path):
    """
    Parse a .docx file and return a list of slide dicts:
        [
            {
                "title": str,
                "level": 1 | 2,
                "bullets": [(text, indent_level), ...]
            },
            ...
        ]
    """
    doc = Document(docx_path)
    slides = []
    current_slide = None

    def flush(slide):
        if slide and (slide["title"] or slide["bullets"]):
            slides.append(slide)

    def new_slide(title, level):
        return {"title": title, "level": level, "bullets": []}

    # Iterate over body children to catch both paragraphs and tables in order
    for child in doc.element.body:
        tag = child.tag

        # ---- Table --------------------------------------------------------
        if is_table_element(child):
            table_text = extract_table_text(child)
            if current_slide is None:
                current_slide = new_slide("Table", 1)
            for line in table_text.splitlines():
                if line.strip():
                    current_slide["bullets"].append((line.strip(), 1))
            current_slide["bullets"].append(("", 0))  # spacer
            continue

        # ---- Paragraph ----------------------------------------------------
        if tag != qn("w:p"):
            continue

        # Reconstruct a docx Paragraph object from the XML element
        from docx.text.paragraph import Paragraph
        para = Paragraph(child, doc)
        text = para.text.strip()
        style = get_paragraph_style(para)

        if not text:
            continue

        if style == "Heading 1":
            flush(current_slide)
            current_slide = new_slide(text, 1)

        elif style == "Heading 2":
            # H2 inside an existing slide → bold sub-bullet
            # H2 with no current slide → treat as a section header slide
            if current_slide is None:
                flush(current_slide)
                current_slide = new_slide(text, 2)
            else:
                current_slide["bullets"].append((f"▸ {text}", 1))

        elif style == "Heading 3":
            if current_slide is None:
                current_slide = new_slide(text, 2)
            current_slide["bullets"].append((f"• {text}", 2))

        else:
            # Normal / body text
            if current_slide is None:
                current_slide = new_slide("Overview", 1)
            current_slide["bullets"].append((text, 1))

    flush(current_slide)
    return slides


def add_title_slide(prs, title, subtitle=""):
    """Add a title/cover slide."""
    layout = prs.slide_layouts[LAYOUT_TITLE_SLIDE]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = title
    if subtitle and len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle
    return slide


def add_content_slide(prs, title, bullets, is_section=False):
    """Add a content slide with title and bullet points."""
    layout_idx = LAYOUT_SECTION_HEADER if is_section else LAYOUT_TITLE_AND_CONTENT
    # Fall back gracefully if the layout doesn't exist
    if layout_idx >= len(prs.slide_layouts):
        layout_idx = min(layout_idx, len(prs.slide_layouts) - 1)

    layout = prs.slide_layouts[layout_idx]
    slide = prs.slides.add_slide(layout)

    # Set title
    if slide.shapes.title:
        slide.shapes.title.text = title

    # Set body / content
    if not bullets:
        return slide

    # Find the body placeholder (index 1)
    body_ph = None
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 1:
            body_ph = ph
            break

    if body_ph is None:
        return slide

    tf = body_ph.text_frame
    tf.word_wrap = True

    first = True
    for text, indent in bullets:
        if not text:
            continue
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()

        p.text = text
        p.level = max(0, indent - 1)

    return slide


def build_presentation(slides_data, output_path, doc_title="Presentation"):
    """Build and save the .pptx file from parsed slide data."""
    prs = Presentation()

    # Widescreen 16:9
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    # Cover slide
    add_title_slide(prs, doc_title)

    for slide_data in slides_data:
        title = slide_data["title"]
        bullets = [(b, i) for b, i in slide_data["bullets"] if b]
        is_section = slide_data["level"] == 2 and not bullets

        add_content_slide(prs, title, bullets, is_section=is_section)

    prs.save(output_path)
    print(f"Saved: {output_path}  ({len(prs.slides)} slides)")


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 docx_to_pptx.py input.docx [output.pptx]")
        sys.exit(1)

    docx_path = sys.argv[1]
    if not os.path.isfile(docx_path):
        print(f"Error: file not found: {docx_path}")
        sys.exit(1)

    # Default output path: same folder, same base name
    if len(sys.argv) >= 3:
        pptx_path = sys.argv[2]
    else:
        base = os.path.splitext(docx_path)[0]
        pptx_path = base + ".pptx"

    print(f"Reading: {docx_path}")
    slides_data = parse_docx(docx_path)
    print(f"Detected {len(slides_data)} slides from headings")

    # Use the first H1 as the presentation title
    doc_title = slides_data[0]["title"] if slides_data else "Presentation"

    build_presentation(slides_data, pptx_path, doc_title=doc_title)


if __name__ == "__main__":
    main()
