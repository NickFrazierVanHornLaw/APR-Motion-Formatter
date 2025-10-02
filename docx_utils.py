from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Marker used inside the template where the variable-length list is injected
SEQ_MARK = "§§SEQ_FACTS§§"

def _insert_paragraph_after(paragraph: Paragraph) -> Paragraph:
    """Insert a new empty paragraph AFTER the given one and return it."""
    new_p = OxmlElement("w:p")
    paragraph._element.addnext(new_p)
    return Paragraph(new_p, paragraph._parent)

def _get_list_def(paragraph: Paragraph):
    """
    Return (numId, ilvl) of the paragraph's numbering definition or (None, None).
    """
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    numPr = pPr.numPr
    if numPr is None:
        return None, None

    numId = None
    ilvl = None
    try:
        if numPr.numId is not None and numPr.numId.val is not None:
            numId = int(numPr.numId.val)
    except Exception:
        numId = None
    try:
        if numPr.ilvl is not None and numPr.ilvl.val is not None:
            ilvl = int(numPr.ilvl.val)
    except Exception:
        ilvl = None
    return numId, ilvl

def _apply_list_def(paragraph: Paragraph, numId, ilvl):
    """
    Apply (numId, ilvl) to a paragraph so it continues the same numbering.
    If numId is None, do nothing (paragraph won't be numbered).
    """
    if numId is None:
        return
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    numPr = pPr.get_or_add_numPr()
    # set numId
    numPr.get_or_add_numId().val = numId
    # set ilvl, default to 0 if None
    lvl = 0 if ilvl is None else ilvl
    numPr.get_or_add_ilvl().val = lvl

def _copy_paragraph_format(src: Paragraph, dst: Paragraph):
    """
    Copy key paragraph-formatting properties to keep margins/placement consistent:
    indentation, spacing, alignment, and style.
    """
    # Style
    try:
        if src.style is not None:
            dst.style = src.style
    except Exception:
        pass

    # Paragraph format (indent/spacing/alignment)
    try:
        s_fmt = src.paragraph_format
        d_fmt = dst.paragraph_format

        d_fmt.left_indent = s_fmt.left_indent
        d_fmt.first_line_indent = s_fmt.first_line_indent
        d_fmt.right_indent = s_fmt.right_indent

        d_fmt.space_before = s_fmt.space_before
        d_fmt.space_after = s_fmt.space_after
        d_fmt.line_spacing = s_fmt.line_spacing
        d_fmt.line_spacing_rule = s_fmt.line_spacing_rule

        d_fmt.keep_together = s_fmt.keep_together
        d_fmt.keep_with_next = s_fmt.keep_with_next
        d_fmt.widow_control = s_fmt.widow_control

        dst.alignment = src.alignment
    except Exception:
        # Best-effort; some attributes may be None depending on style/template
        pass

def expand_marker_into_continuing_list(docx_path: Path, facts_lines: list[str], marker: str = SEQ_MARK):
    """
    Replace the inline marker with new paragraphs placed AFTER the marker's paragraph.
    Each new paragraph inherits:
      - the marker paragraph's style and paragraph_format (indent/spacing/alignment)
      - the marker paragraph's numbering definition (numId/ilvl)
    Result: items line up with the existing list's margins and numbering.
    """
    if not facts_lines:
        return

    doc = Document(docx_path)

    for p in doc.paragraphs:
        if marker in p.text:
            # remove the marker but keep the paragraph text
            p.text = p.text.replace(marker, "").rstrip()

            # capture style/format and numbering definition from the marker paragraph
            numId, ilvl = _get_list_def(p)

            # insert each fact as a new paragraph after the marker paragraph
            anchor = p
            for line in facts_lines:
                new_para = _insert_paragraph_after(anchor)
                # paragraph text must be set after style/format to avoid resetting runs
                _copy_paragraph_format(p, new_para)
                _apply_list_def(new_para, numId, ilvl)
                new_para.add_run(line)
                anchor = new_para  # move anchor forward

            break

    doc.save(docx_path)

def insert_expedited_box(docx_path: Path, text: str):
    """Replace {{ ExpeditedTrue }} with a styled one-cell table (visual 'box')."""
    doc = Document(docx_path)

    for para in doc.paragraphs:
        if "{{ ExpeditedTrue }}" in para.text:
            para.text = ""

            table = doc.add_table(rows=1, cols=1)
            table.style = "Table Grid"
            cell = table.cell(0, 0)

            p = cell.paragraphs[0]
            run = p.add_run(text)
            run.bold = False
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.style.font.size = Pt(12)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)

            para._element.addnext(table._element)
            para._element.getparent().remove(para._element)
            break

    doc.save(docx_path)










