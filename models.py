"""Shared data structures used across the Question Paper Maker pipeline.

Kept dependency-free so every other module (readers, parser, generator,
exporter, UI) can import from here without circular imports.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Tuple


@dataclass(frozen=True)
class Line:
    """A single logical line of text produced by a file reader.

    Attributes:
        text: The raw text of the line (already whitespace-normalised).
        page: Zero-based page index for paginated sources (PDF); ``None`` otherwise.
        list_level: Nesting level if the line was a Word auto-numbered / bulleted
            list item (0 = top level), otherwise ``None``.
        is_heading: True when the source marked the line as a heading style.
        group: For tabular sources (CSV/XLSX/DOCX tables), lines that share the
            same group id belong to one record. ``None`` for free text.
        break_before: True when a blank line or page break preceded this line.
    """

    text: str
    page: Optional[int] = None
    list_level: Optional[int] = None
    is_heading: bool = False
    group: Optional[int] = None
    break_before: bool = False
    list_id: Optional[int] = None  # Word numbering instance (w:numId), used to tell questions from options
    images: Tuple[bytes, ...] = ()  # pictures found on this line (PNG/JPEG/... bytes)
    table: Optional[Tuple[Tuple[str, ...], ...]] = None  # a table that sits inside a question (e.g. match the following)
    number: Optional[int] = None  # serial number printed in the source (table records)


@dataclass(frozen=True)
class QuestionItem:
    """An option (MCQ) or sub-part (a), (b), ... bound to a parent question."""

    label: str
    text: str
    images: Tuple[bytes, ...] = ()  # picture(s) shown in this option


@dataclass
class Question:
    """A parsed, cleaned question ready for selection and export.

    Attributes:
        uid: Stable identifier assigned after parsing (used by the audit table).
        stem: The question text, with numbering and marks annotations removed.
        items: Options or sub-parts bound to this question, in original order.
        source: Name of the uploaded file the question came from.
        kind: ``"mcq"`` if the items are options, ``"subparts"`` if they are
            sub-questions, otherwise ``"descriptive"``.
        flags: Human-readable warnings for the audit table (e.g. very short stem).
    """

    uid: int
    stem: str
    items: List[QuestionItem] = field(default_factory=list)
    source: str = ""
    kind: str = "descriptive"
    flags: List[str] = field(default_factory=list)
    difficulty: str = ""  # name of the block (upload group) the question came from; used for the per-block split
    source_no: int = 0  # the question's number in the source document (0 = unknown)
    also_in: List[str] = field(default_factory=list)  # duplicates of this question removed from other places
    answer: str = ""  # correct option as a letter "A".."E" ("" = unknown)
    images: Tuple[bytes, ...] = ()  # pictures that belong to the question stem
    table: Optional[Tuple[Tuple[str, ...], ...]] = None  # e.g. a match-the-following table (rows of cells)

    @property
    def display_text(self) -> str:
        """Single-line text used in tables and previews."""
        stem = self.stem
        if self.table:
            stem += "  [table: " + " | ".join(" / ".join(row) for row in self.table[:2]) + " …]"
        if self.images:
            stem += "  [image]"
        if not self.items:
            return stem
        joined = "  ".join(f"({it.label}) {it.text or ('[image]' if it.images else '')}" for it in self.items)
        return f"{stem}  {joined}"


@dataclass
class SourceStats:
    """Per-file statistics shown in the upload/audit summary."""

    name: str
    extracted: int = 0
    noise_lines_removed: int = 0
    error: Optional[str] = None
    notes: List[str] = field(default_factory=list)  # e.g. missing or repeated question numbers


@dataclass
class KeyCheck:
    """The verification of one uploaded answer key against the bank it was assigned to."""

    key_name: str
    target: str  # label of the question bank, e.g. "Easy: bank.pdf"
    answers: int = 0  # answers read from the key
    questions: int = 0  # questions of the bank that are in the pool
    matched: int = 0  # questions that received an answer from this key
    extra: int = 0  # key numbers that the bank has no question for
    suggestion: str = ""  # another bank that fits this key better, if any
    ok: bool = False
    message: str = ""


@dataclass
class DuplicateRecord:
    """A question that was left out as a duplicate, and the question it was judged a copy of."""

    removed: "Question"  # the left-out copy (keeps its own options and its own answer)
    kept: "Question"  # the question that stayed in the pool
    reason: str = ""  # "Identical", "Same options in a different order" or "Near-identical"
    similarity: int = 100  # 0-100, text similarity of the two stems
    answer_note: str = ""  # how the two answers compare ("" = nothing to say)
    answer_conflict: bool = False  # both have an answer and they point at different option texts


@dataclass
class ParseReport:
    """Result of parsing every uploaded file into one unified pool."""

    questions: List[Question] = field(default_factory=list)
    duplicates_removed: int = 0
    sources: List[SourceStats] = field(default_factory=list)
    key_notes: List[str] = field(default_factory=list)  # what happened with each uploaded answer key
    key_checks: List[KeyCheck] = field(default_factory=list)  # one verification per uploaded key
    duplicates: List[DuplicateRecord] = field(default_factory=list)  # every left-out copy, for review

    @property
    def total_extracted(self) -> int:
        return len(self.questions)


@dataclass
class PaperMeta:
    """Optional exam-header metadata printed on every generated paper."""

    institution: str = ""
    exam_name: str = ""
    subject_code: str = ""
    exam_date: str = ""
    duration: str = ""
    max_marks: str = ""


@dataclass
class Paper:
    """One generated question paper (one set)."""

    label: str
    questions: List[Question] = field(default_factory=list)
    post: str = ""  # the exam post this set belongs to (empty when there is only one)
    meta: Optional["PaperMeta"] = None  # header for this paper when it differs from the shared one
    shared_with: dict = field(default_factory=dict)  # question uid -> earlier posts that also used it

    @property
    def opening_uids(self) -> tuple:
        """The uids of the first two questions, used by the uniqueness check."""
        return tuple(q.uid for q in self.questions[:2])


def normalize_answer(value: str) -> str:
    """An answer as a letter: "2" -> "B", "c" -> "C"; "" if it is not an option."""
    value = (value or "").strip().strip("().").upper()
    if value in ("A", "B", "C", "D", "E"):
        return value
    if value in ("1", "2", "3", "4", "5"):
        return "ABCDE"[int(value) - 1]
    return ""
