"""Export generated papers as formatted Word (.docx) documents and as a ZIP bundle.

The paper itself never names its set: the set is only in the file name.

Main layout (``QNS.docx`` template): Arial 12 pt, questions numbered 1., 2., ... and
options a., b., ... at 1.5 line spacing, a gap between the question and its options,
at most five questions per page, and the ROUGH WORK page last, on an even page number.
Pictures, "match the following" tables and right-to-left text are written as found.

Fallback layout (only when the template is missing): Arial 12 pt, A4, 2 cm margins.
"""

from __future__ import annotations

import copy
import io
import math
import os
import re
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.image.image import Image as DocxImage
from docx.shared import Cm, Pt, RGBColor, Twips
from docx.text.paragraph import Paragraph

from models import Paper, PaperMeta, Question
from sources import build_answer_key, build_source_report, has_answers

# The sample question paper that the output mirrors. Each set is built from a copy of it.
TEMPLATE_PATH = Path(__file__).with_name("QNS.docx")

NAVY = "1F3864"
_XML_INVALID_RE = re.compile(r"[^\x09\x0A\x0D\x20-퟿-�\U00010000-\U0010FFFF]")


def _clean(text: str) -> str:
    """Remove characters that are illegal in WordprocessingML (e.g. form feeds from PDFs)."""
    return _XML_INVALID_RE.sub(" ", str(text or "")).strip()


# --------------------------------------------------------------------------- #
# XML helpers                                                                 #
# --------------------------------------------------------------------------- #
def _set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill_hex)
    tc_pr.append(shading)


def _add_bottom_border(paragraph, color_hex: str = NAVY, size: int = 12) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color_hex)
    borders.append(bottom)
    p_pr.append(borders)


def _add_field(paragraph, instruction: str, placeholder: str = "1") -> None:
    """Insert a Word field (PAGE, NUMPAGES) that updates automatically on open/print."""

    def _run_with(element) -> None:
        run = paragraph.add_run()
        run._r.append(element)

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    _run_with(begin)

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    _run_with(instr)

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    _run_with(separate)

    text = OxmlElement("w:t")
    text.text = placeholder
    _run_with(text)

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    _run_with(end)


def _set_base_styles(document: Document) -> None:
    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(12)
    r_pr = normal.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        r_fonts.set(qn(attr), "Arial")
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.15


# --------------------------------------------------------------------------- #
# Document sections                                                           #
# --------------------------------------------------------------------------- #
def _write_header(document: Document, meta: PaperMeta) -> None:
    if meta.institution.strip():
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(_clean(meta.institution).upper())
        run.bold = True
        run.font.size = Pt(16)
        run.font.color.rgb = RGBColor.from_string(NAVY)
        p.paragraph_format.space_after = Pt(2)

    if meta.exam_name.strip():
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(_clean(meta.exam_name))
        run.bold = True
        run.font.size = Pt(13)
        p.paragraph_format.space_after = Pt(6)

    details = [
        ("Subject Code", meta.subject_code),
        ("Date", meta.exam_date),
        ("Duration", meta.duration),
        ("Maximum Marks", meta.max_marks),
    ]
    details = [(label, _clean(value)) for label, value in details if _clean(value)]
    if details:
        rows = (len(details) + 1) // 2
        table = document.add_table(rows=rows, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True
        for i, (label, value) in enumerate(details):
            cell = table.cell(i % rows, i // rows)
            para = cell.paragraphs[0]
            para.paragraph_format.space_after = Pt(1)
            key_run = para.add_run(f"{label}: ")
            key_run.bold = True
            para.add_run(value)

    divider = document.add_paragraph()
    divider.paragraph_format.space_after = Pt(10)
    _add_bottom_border(divider)


def _write_question(document: Document, number: int, question: Question) -> None:
    has_items = bool(question.items)

    stem = document.add_paragraph()
    fmt = stem.paragraph_format
    fmt.left_indent = Cm(0.9)
    fmt.first_line_indent = Cm(-0.9)
    fmt.tab_stops.add_tab_stop(Cm(0.9))
    fmt.space_before = Pt(6)
    fmt.space_after = Pt(3)
    fmt.keep_together = True
    fmt.keep_with_next = has_items
    number_run = stem.add_run(f"{number}.")
    number_run.bold = True
    stem.add_run("\t")
    stem.add_run(_clean(question.stem))

    for position, item in enumerate(question.items):
        sub = document.add_paragraph()
        sub_fmt = sub.paragraph_format
        sub_fmt.left_indent = Cm(1.8)
        sub_fmt.first_line_indent = Cm(-0.9)
        sub_fmt.tab_stops.add_tab_stop(Cm(1.8))
        sub_fmt.space_after = Pt(2)
        sub_fmt.keep_together = True
        sub_fmt.keep_with_next = position < len(question.items) - 1
        sub.add_run(f"({item.label})")
        sub.add_run("\t")
        sub.add_run(_clean(item.text))


def _write_footer(document: Document) -> None:
    section = document.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Page ")
    _add_field(p, "PAGE")
    p.add_run(" of ")
    _add_field(p, "NUMPAGES")
    for run in p.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x59, 0x59, 0x59)



# --------------------------------------------------------------------------- #
# Question-paper template (QNS.docx)                                           #
# --------------------------------------------------------------------------- #
# The template is a blank question paper: candidate header, instructions box,
# a BLANK PAGE marker, an empty question area and a ROUGH WORK page. Questions are
# written into the empty area with the template's own fonts and list definitions.
TEMPLATE_FONT = "Arial"
TEMPLATE_FONT_HALF_POINTS = "24"  # Arial 12 pt for questions and options
TEMPLATE_QUESTION_LIST = "2"   # decimal list in the template: "1."
TEMPLATE_OPTION_LIST = "3"     # lower-letter list in the template: "a."
TEMPLATE_MARKS_PER_QUESTION = 2

# Page layout of the question pages.
QUESTIONS_PER_PAGE = 5             # a page never holds more than this many questions
STEM_SPACE_AFTER_PT = 8            # gap between a question and its first option
QUESTION_GAP_PT = 14               # gap after the last option, before the next question
OPTION_LINE_SPACING = 1.5          # line spacing of the options
OPTION_PICTURE_GAP_PT = 6          # gap between options that contain pictures
# Height estimate used to start a new page early when five questions would not fit.
LINE_PT = 13.8                     # one line of Arial 12 pt
PAGE_BUDGET_PT = 680               # usable height of an A4 page with the template's margins, with a safety margin
STEM_CHARS_PER_LINE = 68
OPTION_CHARS_PER_LINE = 52
STEM_PICTURE_MAX_CM = (13.0, 8.0)  # width, height
OPTION_PICTURE_MAX_CM = (5.5, 4.2)


def _find_paragraph(document, fragment: str):
    for paragraph in document.paragraphs:
        if fragment in paragraph.text:
            return paragraph
    raise ValueError(f"Template is missing the text {fragment!r}")


def _find_table(document, fragment: str):
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                if fragment in cell.text:
                    return table
    raise ValueError(f"Template is missing a table containing {fragment!r}")


def _set_paragraph_text(paragraph, text: str, size: Optional[float] = None,
                        bold: Optional[bool] = None, align=None) -> None:
    """Replace a paragraph's text while keeping the font of its first run."""
    first_rpr = None
    for run in paragraph.runs:
        if run._r.rPr is not None:
            first_rpr = copy.deepcopy(run._r.rPr)
            break
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)
    run = paragraph.add_run(_clean(text))
    if first_rpr is not None:
        run._r.insert(0, first_rpr)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if align is not None:
        paragraph.alignment = align


def _set_cell_text(cell, text: str) -> None:
    paragraphs = cell.paragraphs
    _set_paragraph_text(paragraphs[0], text)
    for extra in paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def _new_list_instance(numbering, base_num_id: str) -> str:
    """Add a numbering instance that restarts at 1, so each list starts afresh."""
    base = next((n for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == base_num_id), None)
    if base is None:
        raise ValueError(f"Template numbering {base_num_id} not found")
    abstract_id = base.find(qn("w:abstractNumId")).get(qn("w:val"))
    new_id = str(max(int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))) + 1)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), new_id)
    abstract = OxmlElement("w:abstractNumId")
    abstract.set(qn("w:val"), abstract_id)
    num.append(abstract)
    override = OxmlElement("w:lvlOverride")
    override.set(qn("w:ilvl"), "0")
    start_override = OxmlElement("w:startOverride")
    start_override.set(qn("w:val"), "1")
    override.append(start_override)
    num.append(override)
    numbering.append(num)
    return new_id


def _is_rtl(text: str) -> bool:
    """True when most letters are from a right-to-left script (Arabic, Urdu, Hebrew...)."""
    letters = [c for c in text if c.isalpha()]
    if not letters:
        return False
    rtl = sum(1 for c in letters if unicodedata.bidirectional(c) in ("R", "AL"))
    return rtl * 2 > len(letters)


def _run_properties(rtl: bool = False):
    """Arial 12 pt, set for Latin, complex-script and East Asian text alike."""
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attr), TEMPLATE_FONT)
    rpr.append(fonts)
    for tag in ("w:sz", "w:szCs"):
        size = OxmlElement(tag)
        size.set(qn("w:val"), TEMPLATE_FONT_HALF_POINTS)
        rpr.append(size)
    if rtl:
        rpr.append(OxmlElement("w:rtl"))
    return rpr


def _text_runs(text: str, rtl: bool = False) -> list:
    """Runs for a piece of text in the question font. Line breaks inside the text are kept."""
    runs = []
    for position, part in enumerate(_clean(text).split("\n")):
        run = OxmlElement("w:r")
        run.append(_run_properties(rtl))
        if position:
            run.append(OxmlElement("w:br"))
        text_el = OxmlElement("w:t")
        text_el.set(qn("xml:space"), "preserve")
        text_el.text = part.strip() if position else part
        run.append(text_el)
        runs.append(run)
    return runs


def _picture_box(blob: bytes, max_cm: tuple):
    """Width and height (in EMU) that fit the picture inside ``max_cm`` and keep its shape."""
    try:
        image = DocxImage.from_blob(blob)
        dpi_x, dpi_y = image.horz_dpi or 72, image.vert_dpi or 72
        width_cm = image.px_width / dpi_x * 2.54
        height_cm = image.px_height / dpi_y * 2.54
    except Exception:
        return None
    if width_cm <= 0 or height_cm <= 0:
        return None
    scale = min(1.0, max_cm[0] / width_cm, max_cm[1] / height_cm)
    return Cm(width_cm * scale), Cm(height_cm * scale)


def _add_pictures(paragraph: Paragraph, pictures: Sequence[bytes], max_cm: tuple) -> float:
    """Put pictures in a paragraph. Returns the height they take, in points."""
    height_pt = 0.0
    for blob in pictures:
        box = _picture_box(blob, max_cm)
        if box is None:
            continue
        try:
            paragraph.add_run().add_picture(io.BytesIO(blob), width=box[0], height=box[1])
        except Exception:  # an unreadable picture must not stop the whole paper
            continue
        height_pt = max(height_pt, box[1] / 12700)  # EMU per point
        paragraph.add_run(" ")
    return height_pt


def _paragraph_properties(*, num_id: Optional[str], keep_next: bool, page_break_before: bool,
                          after_pt: float, line_factor: float, rtl: bool, left_twips: Optional[int] = None,
                          list_style: bool = True):
    """A w:pPr in schema order: left aligned, Arial 12 paragraph mark, explicit spacing."""
    p_pr = OxmlElement("w:pPr")
    if list_style:
        style = OxmlElement("w:pStyle")
        style.set(qn("w:val"), "ListParagraph")
        p_pr.append(style)
    if keep_next:
        p_pr.append(OxmlElement("w:keepNext"))
    p_pr.append(OxmlElement("w:keepLines"))
    if page_break_before:
        p_pr.append(OxmlElement("w:pageBreakBefore"))
    if num_id is not None:
        num_pr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), "0")
        num_ref = OxmlElement("w:numId")
        num_ref.set(qn("w:val"), num_id)
        num_pr.append(ilvl)
        num_pr.append(num_ref)
        p_pr.append(num_pr)
    if rtl:
        p_pr.append(OxmlElement("w:bidi"))
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), str(int(after_pt * 20)))
    spacing.set(qn("w:line"), str(int(240 * line_factor)))
    spacing.set(qn("w:lineRule"), "auto")
    p_pr.append(spacing)
    if left_twips is not None:
        indent = OxmlElement("w:ind")
        indent.set(qn("w:left"), str(left_twips))
        p_pr.append(indent)
    contextual = OxmlElement("w:contextualSpacing")
    contextual.set(qn("w:val"), "0")  # the List Paragraph style would otherwise remove the gaps
    p_pr.append(contextual)
    justify = OxmlElement("w:jc")
    justify.set(qn("w:val"), "left")
    p_pr.append(justify)
    p_pr.append(_run_properties())  # the paragraph mark, so the list number is Arial 12 too
    return p_pr


def _list_paragraph(document, num_id: str, text: str, *, keep_next: bool, page_break_before: bool = False,
                    after_pt: float = 0, line_factor: float = 1.0, pictures: Sequence[bytes] = (),
                    max_cm: tuple = STEM_PICTURE_MAX_CM) -> tuple:
    """A numbered paragraph in the template's List Paragraph style. Returns (element, picture height pt)."""
    rtl = _is_rtl(text)
    element = OxmlElement("w:p")
    element.append(_paragraph_properties(
        num_id=num_id, keep_next=keep_next, page_break_before=page_break_before,
        after_pt=after_pt, line_factor=line_factor, rtl=rtl))
    if text:
        for run in _text_runs(text, rtl):
            element.append(run)
    picture_height = 0.0
    if pictures:
        paragraph = Paragraph(element, document._body)
        if text:
            paragraph.add_run().add_break()  # picture goes on the line below the text
        picture_height = _add_pictures(paragraph, pictures, max_cm)
    return element, picture_height


def _picture_paragraph(document, pictures: Sequence[bytes], *, keep_next: bool) -> tuple:
    """A plain paragraph holding the stem's pictures, indented under the question text."""
    element = OxmlElement("w:p")
    element.append(_paragraph_properties(
        num_id=None, keep_next=keep_next, page_break_before=False, after_pt=4, line_factor=1.0,
        rtl=False, left_twips=360, list_style=False))
    height = _add_pictures(Paragraph(element, document._body), pictures, STEM_PICTURE_MAX_CM)
    return element, height


def _spacer_paragraph(points: float = 6):
    element = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    p_pr.append(OxmlElement("w:keepNext"))
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), str(int(points * 20)))
    spacing.set(qn("w:lineRule"), "exact")
    p_pr.append(spacing)
    element.append(p_pr)
    return element


def _table_element(document, grid: Sequence[Sequence[str]]):
    """A "match the following" table: bordered, Arial 12, indented under the question text."""
    rows = [list(row) for row in grid]
    columns = max(len(row) for row in rows)
    table = document.add_table(rows=len(rows), cols=columns)
    tbl = table._tbl
    for child in list(tbl.tblPr):
        tbl.tblPr.remove(child)
    indent_twips = 360
    width_twips = 9026 - indent_twips  # text width of the template's A4 page, less the indent
    table_width = OxmlElement("w:tblW")
    table_width.set(qn("w:w"), str(width_twips))
    table_width.set(qn("w:type"), "dxa")
    tbl.tblPr.append(table_width)
    indent = OxmlElement("w:tblInd")
    indent.set(qn("w:w"), str(indent_twips))
    indent.set(qn("w:type"), "dxa")
    tbl.tblPr.append(indent)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), "4")
        edge.set(qn("w:space"), "0")
        edge.set(qn("w:color"), "000000")
        borders.append(edge)
    tbl.tblPr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl.tblPr.append(layout)
    margins = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        margin = OxmlElement(f"w:{side}")
        margin.set(qn("w:w"), "100")
        margin.set(qn("w:type"), "dxa")
        margins.append(margin)
    tbl.tblPr.append(margins)

    column_width = width_twips // columns
    for grid_col in tbl.tblGrid.findall(qn("w:gridCol")):
        grid_col.set(qn("w:w"), str(column_width))
    for row_index, row in enumerate(rows):
        for col_index in range(columns):
            cell = table.cell(row_index, col_index)
            cell.width = Twips(column_width)
            text = row[col_index] if col_index < len(row) else ""
            paragraph = cell.paragraphs[0]
            p_pr = paragraph._p.get_or_add_pPr()
            for child in list(p_pr):
                p_pr.remove(child)
            spacing = OxmlElement("w:spacing")
            spacing.set(qn("w:before"), "20")
            spacing.set(qn("w:after"), "20")
            spacing.set(qn("w:line"), "240")
            spacing.set(qn("w:lineRule"), "auto")
            p_pr.append(spacing)
            justify = OxmlElement("w:jc")
            justify.set(qn("w:val"), "left")
            p_pr.append(justify)
            if _is_rtl(text):
                p_pr.insert(0, OxmlElement("w:bidi"))
            for run in _text_runs(text, _is_rtl(text)):
                paragraph._p.append(run)
    tbl.getparent().remove(tbl)  # add_table appended it to the end of the body; the caller places it
    return tbl


def _text_lines(text: str, chars_per_line: int) -> int:
    return sum(max(1, math.ceil(len(part) / chars_per_line)) for part in (text or "").split("\n"))


def _picture_height_pt(pictures: Sequence[bytes], max_cm: tuple) -> float:
    heights = [box[1] / 12700 for box in (_picture_box(blob, max_cm) for blob in pictures) if box]
    return max(heights, default=0.0)


def _estimate_height_pt(question: Question) -> float:
    """Rough height of a question block, used to keep a page from overflowing."""
    height = _text_lines(question.stem, STEM_CHARS_PER_LINE) * LINE_PT + STEM_SPACE_AFTER_PT
    height += _picture_height_pt(question.images, STEM_PICTURE_MAX_CM)
    if question.table:
        height += sum(
            max(_text_lines(cell, 24) for cell in row) * LINE_PT + 3 for row in question.table
        ) + 8
    for item in question.items:
        text_height = _text_lines(item.text, OPTION_CHARS_PER_LINE) * LINE_PT
        if item.images:
            height += text_height + _picture_height_pt(item.images, OPTION_PICTURE_MAX_CM) + OPTION_PICTURE_GAP_PT
        else:
            height += text_height * OPTION_LINE_SPACING
    return height + QUESTION_GAP_PT


def _paginate(questions: Sequence[Question]) -> List[bool]:
    """For each question, whether it starts a new page: at most five questions per page, and a
    page is closed early when the next question would not fit."""
    starts: List[bool] = []
    on_page, used = 0, 0.0
    for question in questions:
        height = _estimate_height_pt(question)
        new_page = not starts or on_page >= QUESTIONS_PER_PAGE or used + height > PAGE_BUDGET_PT
        if new_page:
            on_page, used = 0, 0.0
        starts.append(new_page)
        on_page += 1
        used += height
    return starts


def _write_questions(document, rough_work, numbering, questions: Sequence[Question]) -> None:
    """Write the questions before the ROUGH WORK marker."""
    question_list = _new_list_instance(numbering, TEMPLATE_QUESTION_LIST)
    page_starts = _paginate(questions)

    def place(element) -> None:
        rough_work.addprevious(element)

    for question, new_page in zip(questions, page_starts):
        has_below = bool(question.items) or bool(question.table)
        stem, _ = _list_paragraph(
            document, question_list, question.stem,
            keep_next=bool(question.items) or bool(question.table) or bool(question.images),
            page_break_before=new_page,
            after_pt=STEM_SPACE_AFTER_PT if (question.items or question.table or question.images) else QUESTION_GAP_PT,
        )
        place(stem)
        if question.images:
            picture, _ = _picture_paragraph(document, question.images, keep_next=has_below)
            place(picture)
        if question.table:
            place(_table_element(document, question.table))
            place(_spacer_paragraph())
        if question.items:
            option_list = _new_list_instance(numbering, TEMPLATE_OPTION_LIST)
            last = len(question.items) - 1
            for position, item in enumerate(question.items):
                # A multiple line spacing would stretch a picture's line too, so options with
                # pictures use single spacing and a small gap instead.
                with_picture = bool(item.images)
                option, _ = _list_paragraph(
                    document, option_list, item.text, keep_next=position < last,
                    after_pt=QUESTION_GAP_PT if position == last else (OPTION_PICTURE_GAP_PT if with_picture else 0),
                    line_factor=1.0 if with_picture else OPTION_LINE_SPACING,
                    pictures=item.images, max_cm=OPTION_PICTURE_MAX_CM,
                )
                place(option)


def _end_questions_on_even_page(body, rough_work) -> None:
    """Make the ROUGH WORK page start on an even-numbered page, whatever the question count.

    The question pages end with a section break, and the last section (ROUGH WORK) is
    set to start on the next even page. Word inserts a blank page when that is needed.
    """
    final = body.find(qn("w:sectPr"))
    closing = copy.deepcopy(final)
    marker = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "20")
    spacing.set(qn("w:lineRule"), "exact")
    p_pr.append(spacing)
    p_pr.append(closing)  # sectPr is the last child of pPr
    marker.append(p_pr)
    rough_work.addprevious(marker)

    section_type = OxmlElement("w:type")
    section_type.set(qn("w:val"), "evenPage")
    for existing in final.findall(qn("w:type")):
        final.remove(existing)
    final.find(qn("w:pgSz")).addprevious(section_type)
    for title_page in final.findall(qn("w:titlePg")):  # only the cover page has its own footer
        final.remove(title_page)


def _keep_template_spacing(paragraph) -> None:
    """Give a List Paragraph its template look (no gap between items) after the style's
    contextualSpacing was removed for the question list. Keeps the front page as in the sample."""
    if paragraph.style is None or paragraph.style.name != "List Paragraph":
        return
    p_pr = paragraph._p.get_or_add_pPr()
    if p_pr.find(qn("w:contextualSpacing")) is not None:
        return
    element = OxmlElement("w:contextualSpacing")
    later = ("mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
             "textboxTightWrap", "outlineLvl", "divId", "rPr", "sectPr", "pPrChange")
    for child in p_pr:
        if child.tag in {qn(f"w:{name}") for name in later}:
            child.addprevious(element)
            return
    p_pr.append(element)


def _build_from_template(paper: Paper, meta: PaperMeta) -> bytes:
    """Fill the question-paper template for one set. The set's name is not printed in the paper."""
    document = Document(str(TEMPLATE_PATH))
    body = document.element.body
    numbering = document.part.numbering_part.element
    question_count = len(paper.questions)

    # The List Paragraph style removes the gap between paragraphs of the same style; undo that.
    list_style = document.styles["List Paragraph"].element
    for contextual in list_style.iter(qn("w:contextualSpacing")):
        contextual.getparent().remove(contextual)

    # Institution and exam title. The title's blank ("_______") is filled with the exam name.
    if meta.institution.strip():
        _set_paragraph_text(document.paragraphs[0], meta.institution.strip().upper())
    title = _find_paragraph(document, "WRITTEN TEST")
    if meta.exam_name.strip():
        _set_paragraph_text(title, title.text.replace("_______", meta.exam_name.strip()))

    # Candidate block: exam date, duration and maximum marks.
    details = _find_table(document, "Roll No")
    if meta.exam_date.strip():
        _set_cell_text(details.cell(0, 3), meta.exam_date.strip())
    if meta.duration.strip():
        _set_cell_text(details.cell(1, 3), meta.duration.strip())
    max_marks = meta.max_marks.strip() or str(question_count * TEMPLATE_MARKS_PER_QUESTION)
    _set_cell_text(details.cell(2, 3), max_marks)

    # Instructions: state this paper's question count in place of the template's "25".
    instructions = _find_table(document, "Read the following")
    five_options = any(len(question.items) >= 5 for question in paper.questions)
    for paragraph in instructions.rows[0].cells[0].paragraphs:
        _keep_template_spacing(paragraph)
        for run in paragraph.runs:
            if "(25 " in run.text:
                run.text = run.text.replace("(25 ", f"({question_count} ")
            if five_options and "(a), (b), (c) and (d)" in run.text:
                run.text = run.text.replace("(a), (b), (c) and (d)", "(a), (b), (c), (d) and (e)")

    # Question area: between the BLANK PAGE marker and ROUGH WORK.
    blank_marker = _find_paragraph(document, "BLANK PAGE")._p
    rough_work = _find_paragraph(document, "ROUGH WORK")._p
    children = list(body)
    for element in children[children.index(blank_marker) + 1:children.index(rough_work)]:
        if element.tag == qn("w:tbl"):
            raise ValueError("Unexpected table inside the template's question area")
        body.remove(element)

    _write_questions(document, rough_work, numbering, paper.questions)
    _end_questions_on_even_page(body, rough_work)

    # The footer keeps the template's own "Page N of M"; the set is not named anywhere.
    document.core_properties.title = _clean(meta.exam_name) or "Question Paper"
    document.core_properties.author = "Question Paper Maker"

    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def build_paper_docx(paper: Paper, meta: PaperMeta) -> bytes:
    """Render one paper as a .docx, in the sample paper format when ``QNS.docx`` is present."""
    meta = paper.meta or meta
    if TEMPLATE_PATH.exists():
        return _build_from_template(paper, meta)
    return _build_generic_docx(paper, meta)


# --------------------------------------------------------------------------- #
# Public API                                                                  #
# --------------------------------------------------------------------------- #
def _build_generic_docx(paper: Paper, meta: PaperMeta) -> bytes:
    """Fallback layout, used only when the sample paper template is missing."""
    document = Document()
    _set_base_styles(document)

    section = document.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2.0))

    document.core_properties.title = _clean(meta.exam_name) or "Question Paper"
    document.core_properties.author = "Question Paper Maker"
    document.core_properties.subject = _clean(meta.subject_code)

    _write_header(document, meta)
    for number, question in enumerate(paper.questions, start=1):
        _write_question(document, number, question)

    end = document.add_paragraph()
    end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    end.paragraph_format.space_before = Pt(18)
    end_run = end.add_run("*** End of Question Paper ***")
    end_run.italic = True
    end_run.font.size = Pt(10)

    _write_footer(document)

    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def safe_filename(text: str) -> str:
    """Make a filesystem-safe fragment, e.g. ``"Set A"`` -> ``"Set_A"``."""
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", _clean(text)).strip("_")
    return cleaned or "Paper"


def paper_filename(paper: Paper, meta: PaperMeta) -> str:
    """``<exam>_<post>_Set_A.docx``; the post part only exists when the papers are made for several posts."""
    meta = paper.meta or meta
    parts = [safe_filename(meta.exam_name) if meta.exam_name.strip() else ""]
    if paper.post:
        parts.append(safe_filename(paper.post))
    prefix = "_".join(p for p in parts if p) or "Question_Paper"
    return f"{prefix}_{safe_filename(paper.label)}.docx"


def sources_filename(paper: Paper, meta: PaperMeta) -> str:
    return paper_filename(paper, meta)[:-5] + "_Sources.txt"


def build_sources_txt(paper: Paper, meta: PaperMeta) -> bytes:
    """The source report as bytes (UTF-8 with a BOM, so Notepad shows every script correctly)."""
    return build_source_report(paper, paper.meta or meta).encode("utf-8-sig")


def answer_key_filename(paper: Paper, meta: PaperMeta) -> str:
    """File name of the set's answer key (Word)."""
    return paper_filename(paper, meta)[:-5] + "_AnswerKey.docx"


def build_answer_key_docx(paper: Paper, meta: PaperMeta) -> bytes:
    """The set's answer key as a Word document: a title and a Question No. / Option table.

    The layout follows the sample key (heading, "Answer Key", then a two-column table). Options
    are printed a., b., c. ... in the same order as in the paper, so the key uses the same letters.
    A question whose answer is not known shows ``?``.
    """
    meta = paper.meta or meta
    document = Document()
    section = document.sections[0]
    section.page_height, section.page_width = Cm(29.7), Cm(21.0)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2.0))
    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(12)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Arial")

    def centred(text: str, size: int, bold: bool = True) -> None:
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(4)
        run = paragraph.add_run(_clean(text))
        run.bold = bold
        run.font.size = Pt(size)

    heading = _clean(meta.exam_name) or _clean(meta.institution) or "Question Paper"
    centred(heading, 14)
    centred("Answer Key", 14)
    centred(_clean(paper.label), 11, bold=False)
    document.add_paragraph().paragraph_format.space_after = Pt(2)

    table = document.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header = table.rows[0]
    for cell, text in zip(header.cells, ("Question No.", "Option")):
        cell.text = ""
        run = cell.paragraphs[0].add_run(text)
        run.bold = True
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_cell_shading(cell, "D9D9D9")
    # Keep the header on every page if the table runs over.
    header_props = header._tr.get_or_add_trPr()
    header_props.append(OxmlElement("w:tblHeader"))

    for number, question in enumerate(paper.questions, start=1):
        cells = table.add_row().cells
        answer = question.answer.lower() if question.answer else "?"
        for cell, text in zip(cells, (str(number), answer)):
            cell.text = ""
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.paragraphs[0].add_run(text)
    for row in table.rows:
        for cell in row.cells:
            cell.width = Cm(4.5)
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(2)
                paragraph.paragraph_format.space_before = Pt(2)

    known = sum(1 for question in paper.questions if question.answer)
    if known < len(paper.questions):
        note = document.add_paragraph()
        note.paragraph_format.space_before = Pt(8)
        run = note.add_run(f"? = answer not known ({len(paper.questions) - known} of {len(paper.questions)}).")
        run.italic = True
        run.font.size = Pt(10)

    document.core_properties.title = f"{heading} - Answer Key"
    document.core_properties.author = "Question Paper Maker"
    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def build_answer_key_txt(paper: Paper, meta: PaperMeta) -> bytes:
    """The set's answer key as bytes (UTF-8 with a BOM)."""
    return build_answer_key(paper, meta).encode("utf-8-sig")


def zip_filename(meta: PaperMeta) -> str:
    prefix = safe_filename(meta.exam_name) if meta.exam_name.strip() else "Question_Papers"
    return f"{prefix}_All_Sets.zip"


def package_files(papers: Sequence[Paper], meta: PaperMeta) -> List[Tuple[str, bytes]]:
    """Every file of the package as ``(relative path, bytes)``, one folder per set::

        <exam>_All_Sets/
            [<post>/]            (only when the papers are made for several posts)
            Set_A/
                <exam>_Set_A_Question_Paper.docx
                <exam>_Set_A_Answer_Key.docx      (only when an answer is known)
                <exam>_Set_A_Sources.txt
            Set_B/
                ...

    Everything sits inside one top folder, so unzipping never scatters files.
    """
    root = zip_filename(meta)[:-4]
    used: List[tuple] = []
    files: List[Tuple[str, bytes]] = []
    for paper in papers:
        stem = paper_filename(paper, meta)[:-5]  # "<exam>_Set_A"
        post_folder = safe_filename(paper.post) if paper.post else ""
        folder, counter = safe_filename(paper.label), 2
        while (post_folder, folder) in used:  # guard against identical labels
            folder = f"{safe_filename(paper.label)}_{counter}"
            stem = f"{stem}_{counter}"
            counter += 1
        used.append((post_folder, folder))
        prefix = f"{root}/{post_folder}/{folder}/{stem}" if post_folder else f"{root}/{folder}/{stem}"
        files.append((f"{prefix}_Question_Paper.docx", build_paper_docx(paper, meta)))
        if has_answers(paper):
            files.append((f"{prefix}_Answer_Key.docx", build_answer_key_docx(paper, meta)))
        files.append((f"{prefix}_Sources.txt", build_sources_txt(paper, meta)))
    return files


def build_zip(papers: Sequence[Paper], meta: PaperMeta) -> bytes:
    """Bundle every set into one ZIP archive (in memory); see :func:`package_files` for the layout."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path, data in package_files(papers, meta):
            archive.writestr(path, data)
    return buffer.getvalue()


def downloads_dir() -> Path:
    """The user's Downloads folder: ``<home>/Downloads`` (the Windows known folder if it was moved)."""
    if os.name == "nt":
        try:
            import ctypes
            import uuid

            class _Guid(ctypes.Structure):
                _fields_ = [("a", ctypes.c_ulong), ("b", ctypes.c_ushort), ("c", ctypes.c_ushort),
                            ("d", ctypes.c_ubyte * 8)]

            g = uuid.UUID("374DE290-123F-4565-9164-39C4925E467B")  # FOLDERID_Downloads
            guid = _Guid(g.time_low, g.time_mid, g.time_hi_version, (ctypes.c_ubyte * 8)(*g.bytes[8:]))
            path = ctypes.c_wchar_p()
            if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(guid), 0, None, ctypes.byref(path)) == 0:
                return Path(path.value)
        except Exception:  # fall back to the usual place
            pass
    return Path.home() / "Downloads"


def save_package(papers: Sequence[Paper], meta: PaperMeta, base_dir: Path) -> Path:
    """Write the package as ordinary folders under ``base_dir`` (for browsers that refuse .zip downloads).

    A new folder is made every time (``<exam>_All_Sets_<date>_<time>``), so nothing is overwritten.
    Returns that folder.
    """
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    files = package_files(papers, meta)
    top = files[0][0].split("/", 1)[0] if files else zip_filename(meta)[:-4]
    target = Path(base_dir) / f"{top}_{stamp}"
    for path, data in files:
        destination = target / Path(*path.split("/")[1:])
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_bytes(data)
    return target
