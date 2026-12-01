"""File readers: turn each supported upload into a flat list of :class:`Line`.

Supported formats: ``.docx`` (paragraphs, lists and tables, in document order),
``.pdf`` (text layer, page by page), ``.txt``, ``.csv`` and ``.xlsx``.

Readers never decide what a question is; they only preserve structure
(page numbers, list levels, table records). Segmentation lives in ``parser.py``.
"""

from __future__ import annotations

import csv
import io
import os
import re
import unicodedata
from dataclasses import replace
from typing import Dict, List, Optional, Sequence, Tuple

from models import Line

SUPPORTED_EXTENSIONS = (".docx", ".pdf", ".txt", ".csv", ".xlsx")

# Column headers that identify the question text inside a table / spreadsheet.
_STEM_HEADER_RE = re.compile(
    r"^(question|questions|question text|question stem|question description|"
    r"stem|problem|query|statement|item|q)$",
    re.IGNORECASE,
)
# Column headers that identify an option column, e.g. "A", "Option B", "choice c".
_OPTION_HEADER_RE = re.compile(r"^(?:option|opt|choice)?\s*[-_]?\s*([a-e])$", re.IGNORECASE)
# Cells that carry no question content (serial numbers, marks, bare numbers).
_NUMERIC_CELL_RE = re.compile(r"^[\d\s.\-()\[\]/]+$")

# Tables whose cells look like these are candidate-detail / instruction boxes, not question content.
_LAYOUT_CELL_RE = re.compile(
    r"\b(roll\s*no|name of|date of|date and time|signature|invigilator|candidate|instruction|"
    r"duration|maximum marks?|max\.? marks?|time allowed)\b",
    re.IGNORECASE,
)
_SERIAL_CELL_RE = re.compile(r"^\d{1,4}\s*[.)]?$")
RASTER_TYPES = {"image/png", "image/jpeg", "image/gif", "image/bmp", "image/tiff"}  # what Word output can embed

_ZERO_WIDTH_RE = re.compile(r"[​-‍⁠﻿]")
_CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


class ReadError(Exception):
    """Raised when a file cannot be read. The message is shown to the user as-is."""


def normalize_text(value: str) -> str:
    """Normalise Unicode and whitespace for a single line of text.

    NFKC folds compatibility characters (ligatures, full-width digits); zero-width
    and control characters are removed; runs of spaces are collapsed.
    """
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = _ZERO_WIDTH_RE.sub("", text)
    text = _CONTROL_RE.sub(" ", text)
    text = text.replace(" ", " ").replace("\t", " ")
    text = re.sub(r" {2,}", " ", text)
    return text.strip()


def read_file(name: str, data: bytes) -> List[Line]:
    """Read one uploaded file and return its lines in reading order.

    Args:
        name: Original file name (used to pick the reader by extension).
        data: Raw file bytes.

    Raises:
        ReadError: If the file is empty, unsupported, encrypted, corrupted or has
            no extractable text.
    """
    if not data:
        raise ReadError("The file is empty (0 bytes).")

    ext = os.path.splitext(name)[1].lower()
    readers = {
        ".docx": _read_docx,
        ".pdf": _read_pdf,
        ".txt": _read_text,
        ".csv": _read_csv,
        ".xlsx": _read_xlsx,
    }
    if ext not in readers:
        if ext == ".doc":
            raise ReadError("Legacy .doc files are not supported. Please save as .docx.")
        raise ReadError(f"Unsupported file type '{ext or 'none'}'.")

    try:
        lines = readers[ext](data)
    except ReadError:
        raise
    except Exception as exc:  # third-party parsers raise many exception types
        raise ReadError("Could not read this file. It may be corrupted or in an unsupported format.") from exc

    lines = [ln for ln in lines if ln.text or ln.break_before or ln.images or ln.table]
    if not any(ln.text for ln in lines):
        raise ReadError("No readable text was found in this file.")
    return lines


# --------------------------------------------------------------------------- #
# DOCX                                                                        #
# --------------------------------------------------------------------------- #
def _element_images(element, doc) -> Tuple[bytes, ...]:
    """Raster pictures (PNG, JPEG, ...) embedded in a paragraph or table cell, in order."""
    from docx.oxml.ns import qn

    found: List[bytes] = []
    rel_attrs = (qn("r:embed"), qn("r:id"))
    for node in element.iter():
        if node.tag not in (qn("a:blip"), "{urn:schemas-microsoft-com:vml}imagedata"):
            continue
        rid = next((node.get(a) for a in rel_attrs if node.get(a)), None)
        part = doc.part.related_parts.get(rid) if rid else None
        if part is not None and getattr(part, "content_type", "") in RASTER_TYPES and part.blob:
            found.append(bytes(part.blob))
    return tuple(found)


def _looks_like_match_table(rows: Sequence[Sequence[str]]) -> bool:
    """True for a small grid of short cells, such as a "match the following" table."""
    rows = [[c for c in r] for r in rows if any(c for c in r)]
    if len(rows) < 2:
        return False
    width = max(len(r) for r in rows)
    if not 2 <= width <= 5:
        return False
    if any(len(c) > 160 for r in rows for c in r):
        return False
    if sum(1 for r in rows for c in r if c) < 4:
        return False
    return not any(_LAYOUT_CELL_RE.search(c) for r in rows for c in r)


def _style_numbering(style):
    """The numbering (w:numPr) a paragraph style carries, looking through the styles it is based on."""
    seen = 0
    while style is not None and seen < 10:
        p_pr = style.element.pPr
        if p_pr is not None and p_pr.numPr is not None and p_pr.numPr.numId is not None:
            return p_pr.numPr
        style = style.base_style
        seen += 1
    return None


def _read_docx(data: bytes) -> List[Line]:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(io.BytesIO(data))
    lines: List[Line] = []
    pending_break = False
    group_id = 0

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            para = Paragraph(child, doc)
            raw = para.text or ""
            parts = [normalize_text(p) for p in raw.split("\n")]
            parts = [p for p in parts if p]
            images = _element_images(child, doc)
            if not parts and not images:
                pending_break = True
                continue
            if not parts:
                parts = [""]

            style_name = (para.style.name if para.style is not None else "") or ""
            is_heading = style_name.lower().startswith(("heading", "title", "subtitle"))

            list_level: Optional[int] = None
            list_id: Optional[int] = None
            num_pr = child.pPr.numPr if child.pPr is not None else None
            if num_pr is None:
                num_pr = _style_numbering(para.style)  # numbering that comes from the paragraph style
            if num_pr is not None:
                ilvl = num_pr.ilvl
                list_level = int(ilvl.val) if ilvl is not None and ilvl.val is not None else 0
                num_id = num_pr.numId
                if num_id is not None and num_id.val:
                    list_id = int(num_id.val)

            for i, part in enumerate(parts):
                lines.append(
                    Line(
                        text=part,
                        list_level=list_level if i == 0 else None,
                        is_heading=is_heading,
                        break_before=pending_break if i == 0 else False,
                        list_id=list_id if i == 0 else None,
                        images=images if i == 0 else (),
                    )
                )
                pending_break = False

        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            cells = [_unique_row_cells(row, doc) for row in table.rows]
            rows = [[text for text, _ in row] for row in cells]
            pictures = [[imgs for _, imgs in row] for row in cells]
            # Layout tables (candidate details, instruction boxes, signatures) have no
            # question column, so they are skipped rather than read as questions.
            table_lines = _rows_to_lines(rows, group_start=group_id, require_header=True, cell_images=pictures)
            if table_lines:
                group_id = max(ln.group for ln in table_lines) + 1
                if pending_break:
                    table_lines[0] = replace(table_lines[0], break_before=True)
                lines.extend(table_lines)
                pending_break = True
            elif _looks_like_match_table(rows):
                # A grid inside a question ("match the following"): kept whole, as a table.
                grid = tuple(tuple(r) for r in rows if any(r))
                lines.append(Line(text="", table=grid, break_before=pending_break))
                pending_break = True

    return lines


def _unique_row_cells(row, doc=None) -> List[Tuple[str, Tuple[bytes, ...]]]:
    """Return (text, pictures) for each cell of a table row, skipping the duplicates
    python-docx reports for horizontally merged cells."""
    seen = set()
    cells: List[Tuple[str, Tuple[bytes, ...]]] = []
    for cell in row.cells:
        if id(cell._tc) in seen:
            continue
        seen.add(id(cell._tc))
        images = _element_images(cell._tc, doc) if doc is not None else ()
        cells.append((normalize_text(cell.text), images))
    return cells


# --------------------------------------------------------------------------- #
# PDF                                                                         #
# --------------------------------------------------------------------------- #
PDF_MIN_IMAGE_PT = (24.0, 14.0)  # pictures smaller than this (width, height) are bullets or icons


def _pdf_image_signature(image: dict) -> tuple:
    return (round(image["x0"] / 6), round(image["top"] / 6),
            round((image["x1"] - image["x0"]) / 6), round((image["bottom"] - image["top"]) / 6))


def _pdf_usable_images(page, repeated: set) -> List[dict]:
    """Pictures on a page that are content, not logos, bullets or full-page backgrounds."""
    usable = []
    for image in page.images:
        width, height = image["x1"] - image["x0"], image["bottom"] - image["top"]
        if width < PDF_MIN_IMAGE_PT[0] or height < PDF_MIN_IMAGE_PT[1]:
            continue
        if width > 0.92 * page.width and height > 0.92 * page.height:
            continue
        if _pdf_image_signature(image) in repeated:
            continue
        usable.append(image)
    return usable


def _pdf_render(page, box) -> Optional[bytes]:
    """Render a region of a page as PNG bytes (used for pictures)."""
    try:
        x0, top = max(box[0], page.bbox[0]), max(box[1], page.bbox[1])
        x1, bottom = min(box[2], page.bbox[2]), min(box[3], page.bbox[3])
        if x1 - x0 < 2 or bottom - top < 2:
            return None
        buffer = io.BytesIO()
        page.crop((x0, top, x1, bottom)).to_image(resolution=150).original.save(buffer, format="PNG")
        return buffer.getvalue()
    except Exception:
        return None


def _pdf_page_lines(page, page_index: int, repeated: set) -> List[Line]:
    """Lines of one page. Pages with pictures or "match the following" tables are read
    element by element so those stay at their place in the reading order."""
    images = _pdf_usable_images(page, repeated)
    grids = []
    try:
        for table in page.find_tables():
            rows = [[normalize_text(c) for c in row] for row in table.extract()]
            if _detect_header(rows)[0] is None and _looks_like_match_table(rows):
                grids.append((table.bbox, tuple(tuple(r) for r in rows if any(r))))
    except Exception:
        grids = []

    if not images and not grids:
        lines: List[Line] = []
        first = True
        for raw in (page.extract_text() or "").splitlines():
            text = normalize_text(raw)
            if text:
                lines.append(Line(text=text, page=page_index, break_before=first))
                first = False
        return lines

    def outside_tables(obj) -> bool:
        if obj.get("object_type") != "char":
            return True
        cx, cy = (obj["x0"] + obj["x1"]) / 2, (obj["top"] + obj["bottom"]) / 2
        return not any(b[0] <= cx <= b[2] and b[1] <= cy <= b[3] for b, _ in grids)

    text_page = page.filter(outside_tables) if grids else page
    text_lines = [
        (item["top"], item["bottom"], normalize_text(item["text"]))
        for item in text_page.extract_text_lines(strip=True, return_chars=False)
        if normalize_text(item["text"])
    ]
    elements = [(top, 0, bottom, text) for top, bottom, text in text_lines]
    elements += [(bbox[1], 1, bbox[3], grid) for bbox, grid in grids]
    elements.sort(key=lambda e: (e[0], e[1]))

    result: List[Line] = []
    line_tops: List[tuple] = []  # (top, bottom) of each text line in `result`, same index
    first = True
    for top, kind, bottom, payload in elements:
        if kind == 0:
            result.append(Line(text=payload, page=page_index, break_before=first))
            line_tops.append((top, bottom))
        else:
            result.append(Line(text="", page=page_index, table=payload, break_before=first))
            line_tops.append((top, bottom))
        first = False

    for image in sorted(images, key=lambda im: im["top"]):
        png = _pdf_render(page, (image["x0"], image["top"], image["x1"], image["bottom"]))
        if png is None:
            continue
        height = max(image["bottom"] - image["top"], 1.0)
        best, best_overlap = None, 0.0
        for index, (top, bottom) in enumerate(line_tops):
            if result[index].table is not None:
                continue
            overlap = min(bottom, image["bottom"]) - max(top, image["top"])
            if overlap / height > 0.3 and overlap > best_overlap:  # picture sits on the same row as this text
                best, best_overlap = index, overlap
        if best is None:  # otherwise it belongs to the last text line above it
            above = [i for i, (top, _) in enumerate(line_tops)
                     if top <= image["top"] and result[i].table is None]
            best = above[-1] if above else None
        if best is None:
            result.insert(0, Line(text="", page=page_index, break_before=True, images=(png,)))
            line_tops.insert(0, (image["top"], image["bottom"]))
        else:
            result[best] = replace(result[best], images=result[best].images + (png,))
    return result


def _read_pdf(data: bytes) -> List[Line]:
    import pdfplumber

    lines: List[Line] = []
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            if not pdf.pages:
                raise ReadError("The PDF has no pages.")
            repeated: set = set()  # pictures at the same place on 3+ pages are logos / letterheads
            if len(pdf.pages) >= 3:
                counts: Dict[tuple, int] = {}
                for page in pdf.pages:
                    for signature in {_pdf_image_signature(im) for im in page.images}:
                        counts[signature] = counts.get(signature, 0) + 1
                repeated = {sig for sig, n in counts.items() if n >= 3}
            for page_index, page in enumerate(pdf.pages):
                lines.extend(_pdf_page_lines(page, page_index, repeated))
    except ReadError:
        raise
    except Exception as exc:
        msg = str(exc).lower()
        if "password" in msg or "encrypt" in msg:
            raise ReadError("The PDF is password-protected. Remove the password and re-upload.") from exc
        raise ReadError("Could not read this PDF. It may be corrupted or not a valid PDF.") from exc

    if not any(ln.text for ln in lines):
        raise ReadError(
            "No text layer found in this PDF. It looks like a scanned image; run OCR "
            "first or upload the original .docx/.txt."
        )
    return lines


# --------------------------------------------------------------------------- #
# TXT                                                                         #
# --------------------------------------------------------------------------- #
def _decode_text(data: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("latin-1")  # latin-1 never fails


def _read_text(data: bytes) -> List[Line]:
    text = _decode_text(data)
    lines: List[Line] = []
    pending_break = True  # the first line of a file starts a fresh block
    page = 0
    saw_form_feed = False
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if "\f" in raw:  # form feed = page break in many exports
            pending_break = True
            saw_form_feed = True
            page += raw.count("\f")
            raw = raw.replace("\f", " ")
        norm = normalize_text(raw)
        if not norm:
            pending_break = True
            continue
        lines.append(Line(text=norm, break_before=pending_break, page=page))
        pending_break = False
    if not saw_form_feed:  # no pages in this file: a bare number is content, not a page number
        lines = [replace(ln, page=None) for ln in lines]
    return lines


# --------------------------------------------------------------------------- #
# CSV / XLSX                                                                  #
# --------------------------------------------------------------------------- #
def _read_csv(data: bytes) -> List[Line]:
    text = _decode_text(data)
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    rows = [[normalize_text(c) for c in row] for row in csv.reader(io.StringIO(text), dialect)]
    return _rows_to_lines(rows, group_start=0)


def _read_xlsx(data: bytes) -> List[Line]:
    import pandas as pd

    sheets: Dict[str, "pd.DataFrame"] = pd.read_excel(
        io.BytesIO(data), sheet_name=None, header=None, dtype=str, keep_default_na=False, engine="openpyxl"
    )
    lines: List[Line] = []
    group_start = 0
    for frame in sheets.values():
        rows = [[normalize_text(c) for c in row] for row in frame.values.tolist()]
        sheet_lines = _rows_to_lines(rows, group_start=group_start)
        if sheet_lines:
            group_start = max(ln.group for ln in sheet_lines) + 1
            lines.extend(sheet_lines)
    return lines


# --------------------------------------------------------------------------- #
# Tabular helpers (shared by DOCX tables, CSV and XLSX)                       #
# --------------------------------------------------------------------------- #
def _rows_to_lines(
    rows: Sequence[Sequence[str]],
    group_start: int,
    require_header: bool = False,
    cell_images: Optional[Sequence[Sequence[Tuple[bytes, ...]]]] = None,
) -> List[Line]:
    """Convert table rows into grouped lines: one group = one question record.

    If a header row names the question column (e.g. "Question") and option
    columns (e.g. "A", "Option B"), those are used. Otherwise the longest
    non-numeric cell in each row is taken as the stem. ``cell_images`` (DOCX tables)
    holds the pictures of each cell, parallel to ``rows``.
    """
    paired = []
    for index, row in enumerate(rows):
        pictures = list(cell_images[index]) if cell_images is not None else []
        if any(normalize_text(c) for c in row) or any(pictures):
            paired.append((list(row), pictures))
    if not paired:
        return []
    rows = [r for r, _ in paired]

    header_idx, stem_col, option_cols = _detect_header(rows)
    if require_header and header_idx is None:
        return []
    start = header_idx + 1 if header_idx is not None else 0

    lines: List[Line] = []
    group = group_start
    for row, pictures in paired[start:]:
        cells = [normalize_text(c) for c in row]
        pictures = pictures + [()] * (len(cells) - len(pictures))
        stem_index = None
        if stem_col is not None and stem_col < len(cells):
            stem_index = stem_col
        stem = cells[stem_index] if stem_index is not None else ""
        if not stem:
            candidates = [(i, c) for i, c in enumerate(cells)
                          if c and not _NUMERIC_CELL_RE.match(c) and i not in option_cols]
            if candidates:
                stem_index, stem = max(candidates, key=lambda item: len(item[1]))
        stem_images = pictures[stem_index] if stem_index is not None else ()
        if (not stem or _NUMERIC_CELL_RE.match(stem)) and not stem_images:
            continue

        serial = None
        if stem_index is not None:  # a "Sr. No." cell before the question text
            for i in range(stem_index):
                if _SERIAL_CELL_RE.match(cells[i]):
                    serial = int(re.sub(r"\D", "", cells[i]))
                    break
        lines.append(Line(text=stem, group=group, break_before=True, images=tuple(stem_images), number=serial))
        for label, col in option_cols.items():
            option_images = pictures[col] if col < len(pictures) else ()
            if col < len(cells) and not cells[col] and option_images:
                lines.append(Line(text="", group=group, images=tuple(option_images)))
                continue
            if col < len(cells) and cells[col]:
                lines.append(Line(text=f"{label}) {cells[col]}", group=group, images=tuple(option_images)))
        group += 1
    return lines


def _detect_header(rows: Sequence[Sequence[str]]):
    """Find a header row in the first few rows.

    Returns:
        (header_row_index or None, stem column index or None, {label: column index}).
    """
    for idx, row in enumerate(rows[:10]):
        cells = [normalize_text(c) for c in row]
        stem_col = None
        option_cols: Dict[str, int] = {}
        for col, cell in enumerate(cells):
            if not cell:
                continue
            if stem_col is None and _STEM_HEADER_RE.match(cell):
                stem_col = col
            match = _OPTION_HEADER_RE.match(cell)
            if match:
                option_cols[match.group(1).upper()] = col
        if stem_col is not None:
            return idx, stem_col, option_cols
    return None, None, {}
