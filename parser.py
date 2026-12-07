"""Question extraction: noise elimination, segmentation, cleanup and de-duplication.

Pipeline for every uploaded file::

    read_file()  ->  remove_noise()  ->  segment()  ->  finalize()

and for the whole upload::

    dedupe()  ->  ParseReport

Only question stems (and the options / sub-parts bound to them) survive. Headers,
footers, page numbers, section titles, instructions and mark annotations are removed.
"""

from __future__ import annotations

import hashlib
import re
from collections import Counter
from dataclasses import dataclass, field
from typing import Callable, Dict, Iterable, List, Optional, Sequence, Tuple

from rapidfuzz import fuzz, process

from answerkey import apply_answer_keys
from models import DuplicateRecord, Line, ParseReport, Question, QuestionItem, SourceStats, normalize_answer
from readers import ReadError, normalize_text, read_file

# Two stems whose normalised text is at least this similar are treated as duplicates.
NEAR_DUPLICATE_THRESHOLD = 92
# Very short stems are too fragile to fuzzy-match ("Define X." vs "Define Y.").
NEAR_DUPLICATE_MIN_LENGTH = 20

# --------------------------------------------------------------------------- #
# Patterns                                                                    #
# --------------------------------------------------------------------------- #
# "1.", "1)", "Q1.", "Q 1:", "Question 3)"  -> new numbered question
# "Que. 12 text", "Question 3: text", "Q4) text"  -> explicit question number
_Q_KEYWORD_RE = re.compile(r"^(?:Que(?:stion)?s?|Q)\s*\.?\s*(\d{1,3})\s*[.):\-]*(?:\s+|$)", re.IGNORECASE)
# "12. text", "3) text"  -> bare number; an option when it is the next expected option
# Faculties often type "39.Which ..." or "37.. SPECT" with no space; a digit after the dot ("6.5") is a decimal.
_Q_BARE_RE = re.compile(r"^(\d{1,3})\s*[.):]{1,2}(?:\s+|(?=[^\W\d_])|$)")
_NUMBER_SPACE_RE = re.compile(r"^(\d{1,3})\s+([^\W\d_].*)$")
_ROMAN_RE = re.compile(r"^(?:[ivx]+|[IVX]+)$")
# Options never exceed this many in a single MCQ; bare numbers above it start a question.
MAX_OPTIONS = 6
IMAGE_OPTION_TEXT = "[image option: insert manually]"
_FIGURE_RE = re.compile(
    r"\b(figure|diagram|given combination|following figure|shown below|graph|histogram|pie chart|table)\b",
    re.IGNORECASE,
)


def _question_marker(text: str) -> Optional[Tuple[bool, int, str]]:
    """Return (explicit keyword?, question number, remaining text) for a numbered line."""
    match = _Q_KEYWORD_RE.match(text)
    if match:
        return True, int(match.group(1)), text[match.end():].strip()
    match = _Q_BARE_RE.match(text)
    if match:
        return False, int(match.group(1)), text[match.end():].strip()
    return None
# "(a) text", "(iii) text", "(1) text"  -> item bound to the current question
_ITEM_PAREN_RE = re.compile(r"^\(\s*([A-Za-z]{1,5}|[^\W\d_A-Za-z]{1,2}|\d{1,2})\s*\)\s*(.*)$")
# "a) text", "A. text", "iv) text"        -> item bound to the current question
_ITEM_PLAIN_RE = re.compile(r"^([A-Za-z]|[^\W\d_A-Za-z]|[ivxIVX]{2,5})[.)](?:\s+(\S.*))?$")
_BULLET_RE = re.compile(r"^[-*•●▪◦‣–]\s+(\S.*)$")

# Inline options on the same line: "... (a) 3  (b) 5  (c) 7  (d) 9"
_INLINE_OPT_RE = re.compile(r"(?<![^\s(])\(?([a-eA-E])[ \t]?\)\s*(?=\S)")
# "1 . text", "A . text", "a )text": justified or tabbed documents put a space before the label's dot or bracket
_LABEL_GAP_RE = re.compile(r"^(\(?\s*(?:\d{1,3}|[A-Za-z]|[ivxIVX]{2,4}))[ \t\u00a0]+([.):])(?=\s|[^\W\d_]|$)")

# Page numbers and page furniture.
# "Page 3", "3 of 9", "3/9". A bare number is NOT matched here: it may be an option such as "22" or
# "6.5". Bare page numbers are found by position in _bare_page_numbers().
_PAGE_RE = re.compile(r"^(?:page\s*\d{1,4}(?:\s*(?:of|/)\s*\d{1,4})?|\d{1,4}\s*(?:of|/)\s*\d{1,4})$", re.IGNORECASE)
_BARE_NUMBER_RE = re.compile(r"^\d{1,4}$")
_DASH_PAGE_RE = re.compile(r"^[-–—]\s*\d{1,4}\s*[-–—]$")
# "[5]", "(2 marks)", "5 marks": marks printed on a line of their own. A bare "6.5" is not marks.
_MARKS_ONLY_RE = re.compile(
    r"^(?:[\[(]\s*\d+(?:\.\d+)?\s*(?:marks?|mks?|m)?\s*[\])]|\d+(?:\.\d+)?\s*(?:marks?|mks?))$", re.IGNORECASE
)

# Section / unit / chapter headings, e.g. "Part A", "Unit 2: Sorting", "Section B - (2x5)".
_HEADING_RE = re.compile(
    r"^(?:part|section|unit|module|chapter|topic|group|set)\s*[-:–—.]?\s*"
    r"(?:[A-Z]{1,3}\b|\d{1,3}\b|[IVXLC]{1,6}\b|one|two|three|four|five|six|seven|eight|nine|ten)?"
    r"(?:\s*[-:–—(].*)?$",
    re.IGNORECASE,
)

# Instructions and exam-paper metadata.
_INSTRUCTION_RE = re.compile(
    r"^(?:instructions?|directions?|notes?\s*[:\-–]|"
    r"answer\s+(?:all|any|the\s+following|following|the\s+questions?)\b|"
    r"attempt\s+(?:all|any|the\s+following|following)\b|"
    r"choose\s+the\s+(?:correct|best|right)\b|select\s+the\s+(?:correct|best|right)\b|"
    r"read\s+the\s+(?:following|instructions?)\b|"
    r"(?:time|duration)\s*(?:allowed)?\s*[:\-–]|"
    r"(?:max(?:imum)?|total|full)\s*marks?\b|marks?\s*[:\-–]|"
    r"subject\s*(?:code|name)?\s*[:\-–]|"
    r"(?:date|exam|course|class|semester|roll\s*no|name|programme?|institution|college|"
    r"university|department|faculty|branch|school)\s*[:\-–]|"
    r"(?:submitted|downloaded|printed|generated|created|uploaded|exported|attempted|completed)\s+"
    r"(?:on|at|by|from|date)\b|"
    r"(?:https?://|www\.)\S*|"
    r"test\s*(?:id|name|series|code)\s*[:\-–]|"
    r"all\s+questions?\s+carry|"
    r"correct\s+(?:option|answer|response)\b|"
    r"\d+\s+questions?\s*$|"
    r"this\s+(?:question\s+)?paper\s+(?:comprises|contains|consists)\b|"
    r"(?:question|model|sample|mock|previous)\s+(?:paper|bank)\b|"
    r"\(?\s*\d+\s*[x×*]\s*\d+\s*(?:=\s*\d+)?\s*(?:marks?)?\s*\)?$)",
    re.IGNORECASE,
)

# Lines that are only "Q. No." style labels or table titles.
_QUESTION_VERBS = (
    "define|explain|describe|what|why|how|which|state|list|write|discuss|compare|"
    "differentiate|prove|derive|calculate|find|solve|give|name|illustrate|mention|"
    "evaluate|analy[sz]e|justify|examine|draw|construct|show|identify|classify|"
    "enumerate|summari[sz]e|who|when|where|is|are|do|does|can|if|consider|suppose|"
    "let|given"
)
_QUESTION_START_RE = re.compile(rf"^(?:{_QUESTION_VERBS})\b", re.IGNORECASE)

# Mark / outcome annotations at the end of a stem.
_MARKS_TAIL_RES = [
    re.compile(r"\s+[\[(]\s*(?:\d+(?:\.\d+)?\s*[x×*]\s*)?(?:\d+(?:\.\d+)?\s*=\s*)?\d+(?:\.\d+)?\s*(?:marks?|mks?|m)\s*[\])]\s*$", re.IGNORECASE),
    re.compile(r"\s+[\[(]\s*\d+(?:\.\d+)?\s*[\])]\s*$"),
    re.compile(r"\s+\d+(?:\.\d+)?\s*(?:marks?|mks?)\s*$", re.IGNORECASE),
    re.compile(r"\s+[\[(]\s*(?:CO|BTL|BL|LO|K)\s*[-_ ]?\s*\d*[^\])]*[\])]\s*$", re.IGNORECASE),
]
_LEADING_JUNK_RE = re.compile(r"^[\s\-–•*.:]+")

# Decoration that exports and downloads add between questions, e.g.
# "==========SET-3 ============Submitted on 04.11.2024==========".
_SEPARATOR_ONLY_RE = re.compile(r"^[\s=\-_*#~+.·•–—|]{3,}$")
_DECOR_RUN_RE = re.compile(r"[=*#~]{5,}|-{10,}|_{10,}")
_DECOR_SPAN_RE = re.compile(r"\s*[=*#~]{5,}[^?]*?(?:[=*#~]{5,}|$)")  # a run, the text inside it, the closing run
_STAMP_RE = re.compile(
    r"^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}(?:[ ,T]+\d{1,2}:\d{2}(?::\d{2})?\s*(?:am|pm)?)?$", re.IGNORECASE
)
# "Correct Option - 2", "Answer: B", "Ans. (c)": the answer printed under a question.
_ANSWER_LINE_RE = re.compile(
    r"^(?:correct\s+(?:option|answer|response)\s*[-:–.=]*\s*|(?:answer|ans)\s*[-:–.=]+\s*)"
    r"\(?([A-Ea-e1-5])\)?(?:[\s.).:\-].*)?$",
    re.IGNORECASE,
)
_NON_WORD_RE = re.compile(r"[\W_]+", re.UNICODE)


# A stem that ends like a question or a lead-in, in any of the common scripts.
_QUESTION_ENDINGS = ("?", ":", "।", "॥", "؟", "。")


@dataclass
class _Draft:
    """A question while it is still being assembled from lines."""

    stem: str
    items: List[List[str]] = field(default_factory=list)  # [label, text]
    number: int = 0  # the number printed in the source, 0 if none
    ordinal: int = 0  # position of the question in its file
    images: List[bytes] = field(default_factory=list)  # pictures of the stem
    item_images: Dict[int, List[bytes]] = field(default_factory=dict)  # item index -> pictures
    table: Optional[tuple] = None  # a table inside the question (match the following)
    answer: str = ""  # "A".."E" when the file prints "Correct Option - 2" under the question
    stem_base: Optional[str] = None  # the stem before plain lines were folded into it
    cont: List[str] = field(default_factory=list)  # those plain lines (wrapped text, or unlabelled options)


# --------------------------------------------------------------------------- #
# Noise elimination                                                           #
# --------------------------------------------------------------------------- #
def _is_question_like(text: str) -> bool:
    return "?" in text or "؟" in text or text.endswith(("।", "॥")) or bool(_QUESTION_START_RE.match(text))


def _is_noise_line(line: Line) -> bool:
    """Return True for lines that are never part of a question's body."""
    text = line.text
    if not text:
        return not (line.images or line.table)  # a picture or a table on its own line is content
    if _PAGE_RE.match(text) or _DASH_PAGE_RE.match(text) or _MARKS_ONLY_RE.match(text):
        return True
    if _ANSWER_LINE_RE.match(text):
        return False  # kept so that segment() can store it as the question's answer
    if _SEPARATOR_ONLY_RE.match(text) or _STAMP_RE.match(text):
        return True
    if _DECOR_RUN_RE.match(text) and "?" not in text and len(text) <= 160:
        return True  # "==========SET-3 ====Submitted on 04.11.2024==========" (inside a line: see _clean_text)
    if _INSTRUCTION_RE.match(text) and ("?" not in text or text.endswith(":")):
        return True
    if line.group is not None:  # table/spreadsheet records are handled by their own rules
        return False
    if line.list_id is not None:  # Word list items ("USG", "CT") are content, never headings
        return False
    if _HEADING_RE.match(text) and len(text) <= 90 and "?" not in text and not _is_question_like(text):
        return True
    if line.is_heading and not _is_question_like(text):
        return True
    if _question_marker(text) is not None or _match_item(text) is not None:
        return False  # "1. PCYKKW" is an option, even though it is in capitals
    letters = [c for c in text if c.isalpha()]
    if (
        letters
        and text.upper() == text
        and text.lower() != text  # scripts without upper case (Hindi, Tamil, Arabic, Chinese...) are never "all caps"
        and not text.endswith((".", "?"))
        and len(text.split()) <= 6
        and (len(text.split()) >= 2 or len(text) > 5)  # "FDA", "PTC", "ATP": a one-word acronym is an option
        and not _is_question_like(text)
    ):
        return True  # ALL-CAPS section titles such as "PART B" or "MULTIPLE CHOICE"
    return False


def _bare_page_numbers(lines: Sequence[Line]) -> set:
    """Indexes of bare-number lines that are page numbers (PDF only).

    A page number sits at the top or bottom of its page and equals the page's number, or
    follows a steady offset on several pages. A bare number inside the page is content,
    for example the option ``22`` or ``120`` of a question.
    """
    by_page: Dict[int, List[int]] = {}
    for index, ln in enumerate(lines):
        if ln.page is not None:
            by_page.setdefault(ln.page, []).append(index)
    candidates = []  # (index, offset from the page number, is the very first/last line)
    for page, indexes in by_page.items():
        for index in set(indexes[:2] + indexes[-2:]):
            text = lines[index].text
            if _BARE_NUMBER_RE.match(text):
                candidates.append((index, int(text) - (page + 1), index in (indexes[0], indexes[-1])))
    offsets = Counter(offset for _, offset, _ in candidates)
    return {index for index, offset, outermost in candidates if (offset == 0 and outermost) or offsets[offset] >= 2}


def remove_noise(lines: Sequence[Line]) -> Tuple[List[Line], int]:
    """Drop headers, footers, page numbers, headings and instructions.

    Lines repeated on at least 3 pages (running headers/footers in PDFs) are removed
    as well, as long as they sit at the top or bottom of the page, are short, and are not
    questions or options. A common option such as "(d) None of the above" can repeat on
    many pages, but it is in the middle of the page and has an option label, so it stays.

    Returns:
        (kept lines, number of lines removed)
    """
    pages = {ln.page for ln in lines if ln.page is not None}
    by_page: Dict[int, List[int]] = {}
    for index, ln in enumerate(lines):
        if ln.page is not None:
            by_page.setdefault(ln.page, []).append(index)
    edges = {index for indexes in by_page.values() for index in indexes[:3] + indexes[-3:]}  # header / footer zone

    def _is_furniture_candidate(index: int) -> bool:
        ln = lines[index]
        return (
            index in edges
            and _question_marker(ln.text) is None
            and _match_item(ln.text) is None
            and not _ANSWER_LINE_RE.match(ln.text)
        )

    running: set = set()
    if len(pages) >= 3:
        counts: Counter = Counter()
        seen_on_page: set = set()
        for index, ln in enumerate(lines):
            if ln.page is None or len(ln.text) >= 120 or "?" in ln.text or not _is_furniture_candidate(index):
                continue
            # Require real words: otherwise digit-only lines such as "1. 12" and "2. 6"
            # all normalise to the same key and look like a repeated page header.
            if sum(ch.isalpha() for ch in ln.text) < 4:
                continue
            key = (re.sub(r"\d+", "#", ln.text.lower()), ln.page)
            if key in seen_on_page:
                continue
            seen_on_page.add(key)
            counts[key[0]] += 1
        threshold = max(3, int(0.4 * len(pages)))
        running = {text for text, n in counts.items() if n >= threshold}

    page_numbers = _bare_page_numbers(lines)
    kept: List[Line] = []
    removed = 0
    for position, ln in enumerate(lines):
        if position in page_numbers:
            removed += 1
            continue
        if ln.page is not None and _is_furniture_candidate(position) and re.sub(r"\d+", "#", ln.text.lower()) in running:
            removed += 1
            continue
        if _is_noise_line(ln):
            removed += 1
            continue
        kept.append(ln)
    return kept, removed


# --------------------------------------------------------------------------- #
# Segmentation                                                                #
# --------------------------------------------------------------------------- #
def _strip_question_label(text: str) -> str:
    marker = _question_marker(text)
    return marker[2] if marker else text


def _match_item(text: str) -> Optional[List[str]]:
    """Return [label, body] if ``text`` starts with an option/sub-part marker."""
    m = _ITEM_PAREN_RE.match(text)
    if m:
        label, body = m.group(1), m.group(2)
        # "(CT)?" or "(MRI) scan" is wrapped stem text; real labels are one letter, a roman numeral or a number
        if len(label) > 1 and label.isalpha() and label.isascii() and not _ROMAN_RE.match(label) and len(set(label.lower())) > 1:
            return None
        return [label, body]
    m = _ITEM_PLAIN_RE.match(text)
    if m:
        return [m.group(1), m.group(2) or ""]  # "a)" alone: the option is a picture
    return None


def _as_item(text: str) -> List[str]:
    return _match_item(text) or ["", text]


def _typed_question_count(lines: Sequence[Line]) -> int:
    """Lines that start a question by a typed number ("12. Which ...") and are not Word list items."""
    count = 0
    for ln in lines:
        if ln.group is not None or ln.list_level is not None or not ln.text:
            continue
        marker = _question_marker(ln.text)
        if marker and (len(marker[2].split()) >= 4 or "?" in marker[2]):
            count += 1
    return count


def _question_list_id(lines: Sequence[Line]) -> Optional[int]:
    """Identify the Word list that holds the questions.

    The question list is the one whose items most often end with "?". If no list
    has question marks, the most used list is taken. Returns ``None`` for files
    without Word lists.
    """
    with_marks: Counter = Counter()
    all_items: Counter = Counter()
    for ln in lines:
        if ln.list_id is None or ln.group is not None:
            continue
        all_items[ln.list_id] += 1
        if ln.text.rstrip().endswith("?"):
            with_marks[ln.list_id] += 1
    if with_marks:
        return with_marks.most_common(1)[0][0]
    if _typed_question_count(lines) >= 3:
        return None  # the questions are typed ("1. ..."); every Word list is an option list
    if all_items:
        # Question items are separated by their options, so the list's items come in runs of one;
        # an option list comes in runs of four or five. The list with the shortest runs holds the questions.
        runs: Counter = Counter()
        previous = None
        for ln in lines:
            if ln.list_id is None or ln.group is not None:
                continue
            if ln.list_id != previous:
                runs[ln.list_id] += 1
            previous = ln.list_id
        return min(all_items, key=lambda list_id: (all_items[list_id] / runs[list_id], -all_items[list_id]))
    return None


def _add_item(draft: _Draft, label: str, text: str, images: Sequence[bytes] = ()) -> None:
    draft.items.append([label, text])
    if images:
        draft.item_images.setdefault(len(draft.items) - 1, []).extend(images)


def _attach_images(draft: _Draft, images: Sequence[bytes]) -> None:
    """Pictures on a continuation line belong to the last option, or to the stem if there is none."""
    if not images:
        return
    if draft.items:
        draft.item_images.setdefault(len(draft.items) - 1, []).extend(images)
    else:
        draft.images.extend(images)


_SENTENCE_END = ("?", ":", ".", "!", "\u0964", "\u0965", "\u061f", "\u3002")


def _split_unlabelled_options(draft: _Draft) -> None:
    """Options with no label ("Alpha", "Beta", "Gamma", "Delta" on four lines under the question).

    They were folded into the stem as wrapped text. When a question ends with a block of 4 or 5
    short lines, that block is its options, and any lines before it are the rest of the stem.
    """
    if draft.items or len(draft.cont) < 4 or draft.stem_base is None:
        return
    lines = list(draft.cont)
    stem = draft.stem_base
    while len(lines) > 4:
        finished = stem.rstrip().endswith(_SENTENCE_END)
        if len(lines) == 5 and finished and not lines[0][:1].islower():
            break  # a finished question followed by five short lines: five options
        if len(lines) > 5 and finished:
            return  # too many lines to be one option block
        stem = f"{stem} {lines.pop(0)}".strip()
    if any(len(line) > 90 or len(line.split()) > 14 for line in lines):
        return
    draft.stem = stem
    draft.items = [[str(i), line] for i, line in enumerate(lines, start=1)]
    draft.cont = []


def segment(lines: Sequence[Line]) -> List[_Draft]:
    """Group cleaned lines into questions, binding options and sub-parts to their parent.

    Rules, in priority order:
      1. Table/spreadsheet lines: the first line of a record is the stem, the rest are items.
      2. Numbered markers ("1.", "Q2)") or top-level Word list items start a question.
      3. Indented Word list items, "(a)" / "a)" markers and bullets attach to the
         current question (a bullet starts a new question unless the previous stem ends with ":").
      4. Plain text continues the current question if it is numbered-mode text, or
         starts lower-case in free-text mode; otherwise it starts a new question.

    Pictures stay with the line they were found on; a table inside a question
    ("match the following") is bound to the question's stem.
    """
    numbered_markers = sum(
        1 for ln in lines
        if ln.group is None and (_question_marker(ln.text) is not None or ln.list_level == 0)
    )
    numbered_mode = numbered_markers >= 2
    question_list = _question_list_id(lines)

    typed_mode = _typed_question_count(lines) >= 3
    option_list: Dict[str, Optional[int]] = {"id": None}  # the Word list the current question's options come from

    drafts: List[_Draft] = []
    current: Optional[_Draft] = None
    current_group: Optional[int] = None
    last_number = 0  # number of the most recent question, used to tell options from questions
    last_explicit = False  # whether that question used a "Que. N" style keyword

    def start(stem: str, number: int = 0, images: Sequence[bytes] = ()) -> _Draft:
        draft = _Draft(stem=stem, number=number, ordinal=len(drafts) + 1, images=list(images))
        option_list["id"] = None
        drafts.append(draft)
        return draft

    for ln in lines:
        text = _LABEL_GAP_RE.sub(r"\1\2", ln.text)

        if ln.table is not None:
            if current is not None and current.table is None:
                current.table = ln.table  # a table with no question above it is page furniture
            continue

        answer = _ANSWER_LINE_RE.match(text) if ln.group is None else None
        if answer:
            if current is not None:
                current.answer = normalize_answer(answer.group(1))
            continue

        if ln.group is not None:
            if current is None or ln.group != current_group:
                current = start(_strip_question_label(text), ln.number or 0, ln.images)
                current_group = ln.group
            else:
                if text:
                    label, body = _as_item(text)
                else:  # picture-only option cell
                    label, body = chr(ord("A") + len(current.items)), ""
                _add_item(current, label, body, ln.images)
            continue

        if not text:  # a picture on its own paragraph
            if current is None:
                continue
            is_option_list = (
                question_list is not None and ln.list_id is not None and ln.list_id != question_list
                and (ln.list_level or 0) == 0
            )
            if is_option_list or (ln.list_level or 0) > 0:
                _add_item(current, str(len(current.items) + 1), "", ln.images)
            elif ln.list_level == 0 and ln.list_id == question_list:
                current = start("", 0, ln.images)  # a numbered question whose stem is a picture
            else:
                _attach_images(current, ln.images)
            continue

        marker = _question_marker(text)
        if marker is None and typed_mode and ln.list_level is None and ln.group is None:
            # "30 xeroradiography is mainly used for cancer:" - the dot after the number was forgotten
            missing_dot = _NUMBER_SPACE_RE.match(text)
            if missing_dot and int(missing_dot.group(1)) == last_number + 1 and len(missing_dot.group(2).split()) >= 4:
                marker = (False, int(missing_dot.group(1)), missing_dot.group(2))
        if marker is not None:
            explicit, number, rest = marker
            # A bare "2." directly after a question is its option 2, not question 2,
            # unless it is the next question number. "Que. N" is always a new question.
            # "Arrange the words: 1. ... 5. ..." followed by answer options restarting at 1:
            # the earlier numbered list belongs to the stem, so fold it back in.
            if (
                not explicit
                and number == 1
                and current is not None
                and len(current.items) >= MAX_OPTIONS - 1  # 5+ numbered lines: a list, not options
                and all(lbl.isdigit() for lbl, _ in current.items)
            ):
                listed = " ".join(f"{lbl}. {body}" for lbl, body in current.items)
                current.stem = f"{current.stem} {listed}".strip()
                current.items = []
                for pictures in current.item_images.values():
                    current.images.extend(pictures)
                current.item_images = {}
            # If the paper numbers its questions with "Que. N", bare numbers are options.
            # Otherwise a bare number is an option only if it is not the next question number.
            reads_like_question = len(rest.split()) >= 6 or "?" in rest
            is_option = (
                not explicit
                and current is not None
                and all(lbl.isdigit() for lbl, _ in current.items)  # "(a) .. (d)" options never take "5."
                and number == len(current.items) + 1
                and number <= MAX_OPTIONS
                and (bool(current.items) or last_explicit or number != last_number + 1)
                # four numbered options, then "5. A long sentence": that is question 5, not option 5
                and not (len(current.items) >= 4 and number == last_number + 1 and reads_like_question)
            )
            if is_option:
                _add_item(current, str(number), rest, ln.images)
            else:
                current = start(rest, number, ln.images)
                last_number = number
                last_explicit = explicit
            continue

        # Word lists: items of the question list start questions; items of any other
        # list (typically a., b., c. option lists) are options of the current question.
        if (
            (question_list is not None or typed_mode)
            and ln.list_id is not None
            and ln.list_id != question_list
            and current is not None
            and (ln.list_level or 0) == 0
        ):
            # Faculties mix layouts: a list item of another list can still be the next question
            # (it ends with "?", the previous question already has its options, or the list changed).
            asks = text.rstrip().endswith(("?", "؟")) and len(text.split()) >= 4
            complete = len(current.items) >= MAX_OPTIONS
            switched = len(current.items) >= 4 and option_list["id"] not in (None, ln.list_id)
            if not ((asks and len(current.items) >= 2) or complete or switched):
                option_list["id"] = ln.list_id
                _add_item(current, str(len(current.items) + 1), text, ln.images)
                continue
            current = start(text, 0, ln.images)
            continue

        if ln.list_level == 0:
            current = start(text, 0, ln.images)
            continue

        if ln.list_level is not None and ln.list_level > 0 and current is not None:
            label, body = _as_item(text)
            _add_item(current, label, body, ln.images)
            continue

        bullet = _BULLET_RE.match(text)
        if bullet:
            body = bullet.group(1)
            if current is not None and current.stem.rstrip().endswith(":"):
                label, item_body = _as_item(body)
                _add_item(current, label, item_body, ln.images)
            else:
                current = start(body, 0, ln.images)
            continue

        item = _match_item(text)
        if item is not None and current is not None:
            label, body = item
            plain = _ITEM_PLAIN_RE.match(text) is not None
            if plain and _ROMAN_RE.match(label) and not current.items:
                # "I. Some jams are honeys." inside a statements question is body text.
                current.stem = f"{current.stem} {label}. {body}".strip()
                _attach_images(current, ln.images)
            else:
                _add_item(current, label, body, ln.images)
            continue

        if current is None:
            # In numbered papers, unnumbered text before the first question is usually a
            # title or banner ("Physics Question Bank"), so only keep question-like text.
            if numbered_mode and not _is_question_like(text):
                continue
            current = start(text, 0, ln.images)
            continue

        continues = numbered_mode or text[0].islower()
        if not continues:
            current = start(text, 0, ln.images)
        elif current.items:
            current.items[-1][1] = f"{current.items[-1][1]} {text}".strip()
            _attach_images(current, ln.images)
        else:
            if current.stem_base is None:
                current.stem_base = current.stem
            current.cont.append(text)
            current.stem = f"{current.stem} {text}".strip()
            _attach_images(current, ln.images)

    for draft in drafts:
        _split_unlabelled_options(draft)
    return drafts


# --------------------------------------------------------------------------- #
# Cleanup and classification                                                  #
# --------------------------------------------------------------------------- #
def _clean_text(value: str) -> str:
    text = normalize_text(value)
    text = _DECOR_SPAN_RE.sub(" ", text)
    text = _DECOR_RUN_RE.sub(" ", text)
    text = _LEADING_JUNK_RE.sub("", text)
    for pattern in _MARKS_TAIL_RES:
        text = pattern.sub("", text)
    text = _LEADING_JUNK_RE.sub("", text)
    return normalize_text(text)


def _split_inline_options(stem: str) -> Tuple[str, List[List[str]]]:
    """Split "Stem (a) x (b) y (c) z" into a stem and ordered options.

    Only splits when a consecutive run starting at "a" with at least two labels
    is found, so ordinary parentheses in text are left alone. If nothing precedes
    "(a)", the stem is returned empty and the sub-parts are the question body.
    """
    matches = list(_INLINE_OPT_RE.finditer(stem))
    labels = [m.group(1).lower() for m in matches]
    for i in range(len(matches) - 1):
        if labels[i] == "a" and labels[i + 1] == "b":
            run = [matches[i]]
            for j in range(i + 1, len(matches)):
                if labels[j] == chr(ord("a") + len(run)):
                    run.append(matches[j])
                else:
                    break
            head = stem[: run[0].start()].strip()
            items = []
            for k, m in enumerate(run):
                end = run[k + 1].start() if k + 1 < len(run) else len(stem)
                items.append([m.group(1), stem[m.end():end].strip()])
            return head, items
    return stem, []


def _expand_inline_item(label: str, body: str) -> List[List[str]]:
    """Expand an item line that carries its following siblings, e.g. ``(a) Joule (b) Newton``."""
    if not label or len(label) != 1 or not label.isalpha():
        return [[label, body]]
    matches = list(_INLINE_OPT_RE.finditer(body))
    expected = chr(ord(label.lower()) + 1)
    run = []
    for m in matches:
        if m.group(1).lower() == expected:
            run.append(m)
            expected = chr(ord(expected) + 1)
        else:
            break
    if not run:
        return [[label, body]]
    expanded: List[List[str]] = [[label, body[: run[0].start()].strip()]]
    for k, m in enumerate(run):
        end = run[k + 1].start() if k + 1 < len(run) else len(body)
        expanded.append([m.group(1), body[m.end():end].strip()])
    return expanded


_EMBEDDED_LABEL_RE = re.compile(r"^(.*?\S)\s+\(?([A-Ea-e])[.)]\s*(\S.*)$")


def _split_merged_options(raw_items: List[list]) -> List[list]:
    """Repair options typed on one line, e.g. ``1947 d.1945`` (the next option's label is inside the text).

    Only used when the question has fewer than 4 options and the split gives exactly 4 or 5, with the
    embedded label being the next letter in sequence.
    """
    if not 2 <= len(raw_items) < 4 or any(item[2] for item in raw_items):
        return raw_items
    result: List[list] = []
    for label, text, pictures in raw_items:
        while True:
            match = _EMBEDDED_LABEL_RE.match(text)
            if not match or match.group(2).lower() != chr(ord("a") + len(result) + 1):
                break
            result.append([label, match.group(1), ()])
            label, text = match.group(2), match.group(3)
        result.append([label, text, pictures])
    return result if len(result) in (4, 5) else raw_items


def finalize(draft: _Draft, source: str) -> Optional[Question]:
    """Turn a draft into a clean :class:`Question`, or ``None`` if it is not a question."""
    stem = _clean_text(draft.stem)
    stem_images = tuple(draft.images)
    table = draft.table

    raw_items: List[list] = []  # [label, text, pictures]
    for index, (lbl, body) in enumerate(draft.items):
        pictures = tuple(draft.item_images.get(index, ()))
        for k, (sub_lbl, sub_body) in enumerate(_expand_inline_item(lbl, body)):
            text = _clean_text(sub_body)
            sub_pictures = pictures if k == 0 else ()
            # Numbered options are kept even when blank (usually an image option),
            # so the option sequence stays intact and the gap can be flagged.
            if text or sub_lbl.isdigit() or sub_pictures:
                raw_items.append([sub_lbl, text, sub_pictures])

    if not raw_items:
        stem, inline = _split_inline_options(stem)
        raw_items = [[lbl, _clean_text(body), ()] for lbl, body in inline if _clean_text(body)]

    split_items = _split_merged_options(raw_items)
    if split_items is not raw_items:
        raw_items = split_items
        merged_fix = True
    else:
        merged_fix = False

    has_pictures = bool(stem_images) or any(item[2] for item in raw_items)
    if not stem and not raw_items and not has_pictures:
        return None
    if not stem and not has_pictures and not any(ch.isalnum() for item in raw_items for ch in item[1]):
        return None
    if stem and not has_pictures and not any(ch.isalnum() for ch in stem):
        return None
    if not raw_items and stem.endswith(":") and not (table or stem_images):
        return None  # an orphaned intro such as "Match the following:"

    # MCQ: uppercase option labels (A) B) C) from a table or "A." lists), or lowercase
    # a)-d) labels after a question mark / colon stem with short option texts.
    labels = [item[0] for item in raw_items]
    count = len(raw_items)
    numeric_ok = (
        2 <= count <= MAX_OPTIONS
        and all(lbl.isdigit() for lbl in labels)
        and [int(lbl) for lbl in labels] == list(range(1, count + 1))
    )
    sequence_ok = (
        2 <= count <= MAX_OPTIONS
        and all(len(lbl) == 1 and lbl.isalpha() for lbl in labels)
        and [lbl.lower() for lbl in labels] == [chr(ord("a") + i) for i in range(count)]
    )
    upper_labels = sequence_ok and all(lbl.isupper() for lbl in labels)
    short_options = all(len(item[1].split()) <= 12 for item in raw_items)
    plain_options = (
        count in (4, 5) and short_options and not any(item[1].rstrip().endswith(("?", ".", "\u0964")) for item in raw_items)
    )  # "Who implements formulary review" (a) FDA (b) PTC (c) PCI (d) MCI
    lower_mcq = sequence_ok and short_options and (stem.rstrip().endswith(_QUESTION_ENDINGS) or plain_options)
    # Options labelled in another script, e.g. (क) (ख) (ग) (घ) or (أ) (ب) (ج) (د).
    other_script_mcq = (
        2 <= count <= MAX_OPTIONS
        and all(len(lbl) == 1 and lbl.isalpha() for lbl in labels)
        and len({lbl.lower() for lbl in labels}) == count
        and not any(lbl.isascii() for lbl in labels)
        and (stem.rstrip().endswith(_QUESTION_ENDINGS) or has_pictures)
        and short_options
    )
    # Word list sub-items under a question carry no printed label (the label is the list bullet).
    unlabelled_mcq = (
        2 <= count <= MAX_OPTIONS
        and not any(labels)
        and bool(stem)
        and (count in (4, 5) or not stem.rstrip().endswith(":"))
    )
    if numeric_ok or upper_labels or lower_mcq or other_script_mcq or unlabelled_mcq:
        kind = "mcq"
    elif raw_items:
        kind = "subparts"
    else:
        kind = "descriptive"

    # Re-label options/sub-parts sequentially so the paper reads cleanly.
    if kind == "mcq":
        bound = [
            QuestionItem(label=chr(ord("A") + i), text=item[1] or ("" if item[2] else IMAGE_OPTION_TEXT),
                         images=tuple(item[2]))
            for i, item in enumerate(raw_items)
        ]
    elif kind == "subparts":
        bound = [
            QuestionItem(label=chr(ord("a") + i) if i < 26 else str(i + 1), text=item[1], images=tuple(item[2]))
            for i, item in enumerate(raw_items)
        ]
    else:
        bound = []

    flags: List[str] = []
    if merged_fix:
        flags.append("two options were typed on one line and were split: check them")
    if not stem and not has_pictures:
        flags.append("no question text found: check the source PDF")
    if stem and len(stem.split()) < 3 and not has_pictures:
        flags.append("very short stem")
    if any(item.text == IMAGE_OPTION_TEXT for item in bound):
        flags.append("image option(s): insert manually")
    if kind == "mcq" and len(bound) not in (4, 5):
        flags.append(f"{len(bound)} options (expected 4 or 5)")
    answer = draft.answer
    if answer and kind == "mcq" and "ABCDE".index(answer) >= len(bound):
        flags.append(f"answer {answer} but only {len(bound)} options")
    if _FIGURE_RE.search(stem) and not (has_pictures or table):
        flags.append("refers to a figure or table: check it is complete")
    if len(stem) > 700:
        flags.append("very long: may contain merged questions")

    return Question(
        uid=-1, stem=stem, items=bound, source=source, kind=kind, flags=flags,
        source_no=draft.number or draft.ordinal, images=stem_images, table=table, answer=answer,
    )


def extract_questions(lines: Sequence[Line], source: str) -> Tuple[List[Question], int]:
    """Run noise removal, segmentation and finalisation for one file's lines.

    Returns:
        (questions, number of noise lines removed + fragments discarded)
    """
    kept, removed = remove_noise(lines)
    questions: List[Question] = []
    dropped = 0
    from_pdf = source.lower().endswith(".pdf")
    last_number = 0
    for draft in segment(kept):
        question = finalize(draft, source)
        if question is None:
            dropped += 1
            continue
        # A question without a printed number continues the count, so fragments that were
        # dropped do not shift the numbers of the questions after them.
        question.source_no = draft.number or last_number + 1
        last_number = question.source_no
        if from_pdf and (question.images or any(item.images for item in question.items)):
            question.flags.append("picture taken from the PDF: check its position")
        questions.append(question)
    return questions, removed + dropped


# --------------------------------------------------------------------------- #
# De-duplication                                                              #
# --------------------------------------------------------------------------- #
def _key(text: str) -> str:
    return _NON_WORD_RE.sub(" ", text.lower()).strip()


def _numbers(text: str) -> Tuple[str, ...]:
    """Digit sequences in a stem. Numbers are content, so "x + 2 = 5" != "x + 3 = 5"."""
    return tuple(re.findall(r"\d+(?:[.,]\d+)?", text))


def _picture_signature(pictures: Sequence[bytes]) -> str:
    """A short fingerprint of a question's or option's pictures ("" when there are none)."""
    if not pictures:
        return ""
    digest = hashlib.md5()
    for blob in pictures:
        digest.update(blob)
    return digest.hexdigest()[:10]


def _table_text(table: Optional[tuple]) -> str:
    return " ".join(cell for row in table for cell in row) if table else ""


def _origin(question: Question) -> str:
    """Where a removed duplicate came from, e.g. ``Medium: bank.docx, question 12``."""
    return f"{question.source}, question {question.source_no}" if question.source_no else question.source


def _option_key(item: QuestionItem) -> str:
    return _key(item.text) + "#" + _picture_signature(item.images)


def _answer_option(question: Question) -> Optional[str]:
    """The content of the option the question's answer letter points at (None if unknown)."""
    if not question.answer:
        return None
    position = ord(question.answer[0].upper()) - ord("A")
    if 0 <= position < len(question.items):
        return _option_key(question.items[position])
    return None


def _merge_answers(kept: Question, removed: Question) -> Tuple[str, bool]:
    """Compare the answers of a question and its duplicate by option *text*, not by letter.

    The copy may list the options in another order, so "B" in one is not "B" in the other.
    A missing answer on the kept question is filled in from the copy, translated to the kept
    question's own option letter. Returns (note, conflict).
    """
    if not removed.answer:
        return "", False
    wanted = _answer_option(removed)
    if wanted is None:
        return f"duplicate's answer {removed.answer} does not point at one of its options", False
    keys = [_option_key(i) for i in kept.items]
    if kept.answer:
        current = _answer_option(kept)
        if current == wanted:
            return "answers agree", False
        note = f"answers differ: kept copy says {kept.answer}, the duplicate says {removed.answer} (different option)"
        kept.flags.append("answer differs from its duplicate: check the key")
        return note, True
    if wanted in keys:
        kept.answer = chr(ord("A") + keys.index(wanted))
        return f"answer {kept.answer} taken from the duplicate", False
    return "duplicate has an answer but its option is not among the kept question's options", False


def dedupe(
    questions: Iterable[Question], records: Optional[List[DuplicateRecord]] = None
) -> Tuple[List[Question], int]:
    """Remove exact and near-identical questions, keeping the first occurrence.

    Two questions are duplicates when their stems are identical, or nearly so
    (ratio of at least :data:`NEAR_DUPLICATE_THRESHOLD`) and contain the same numbers,
    *and* their options also match. Shared stems with different options (for example
    several "Directions: choose the correctly spelt word" questions) are kept.
    Pictures count as content: the same words over a different figure are not duplicates.
    Options listed in a different order are the same question.

    Every removed copy is appended to ``records`` (when given) with the question it duplicates.

    Returns:
        (unique questions in original order, number removed)
    """
    unique: List[Question] = []
    exact_seen: Dict[str, int] = {}  # exact key -> index into `unique`
    # numbers signature -> list of (stem key, options key, index into `unique`)
    index: Dict[Tuple[str, ...], List[Tuple[str, str, int]]] = {}
    removed = 0

    for question in questions:
        stem_key = _key(question.stem + " " + _table_text(question.table))
        stem_pictures = _picture_signature(question.images)
        item_keys = [_key(i.text) + "#" + _picture_signature(i.images) for i in question.items]
        items_key = "|".join(item_keys)
        exact_key = f"{stem_key}|{stem_pictures}|{items_key}"
        sorted_key = f"{stem_key}|{stem_pictures}|{'|'.join(sorted(item_keys))}"
        twin = exact_seen.get(exact_key, exact_seen.get(sorted_key))
        if twin is not None:
            kept = unique[twin]
            kept.also_in.append(_origin(question))
            note, conflict = _merge_answers(kept, question)
            if records is not None:
                same_order = exact_seen.get(exact_key) is not None
                records.append(DuplicateRecord(
                    removed=question, kept=kept, similarity=100, answer_note=note, answer_conflict=conflict,
                    reason="Identical" if same_order else "Same options in a different order",
                ))
            removed += 1
            continue

        numbers = _numbers(question.stem) + (stem_pictures,)
        candidates = index.get(numbers, [])
        is_duplicate = False
        if len(stem_key) >= NEAR_DUPLICATE_MIN_LENGTH and candidates:
            similar = process.extract(
                stem_key,
                [c[0] for c in candidates],
                scorer=fuzz.ratio,
                score_cutoff=NEAR_DUPLICATE_THRESHOLD,
                limit=None,
            )
            for _, score, pos in similar:
                _, other_items_key, _ = candidates[pos]
                if not items_key or not other_items_key or (
                    fuzz.ratio(items_key, other_items_key) >= NEAR_DUPLICATE_THRESHOLD
                ):
                    is_duplicate = True
                    kept = unique[candidates[pos][2]]
                    kept.also_in.append(_origin(question))
                    note, conflict = _merge_answers(kept, question)
                    if records is not None:
                        records.append(DuplicateRecord(
                            removed=question, kept=kept, similarity=int(score), answer_note=note,
                            answer_conflict=conflict, reason="Near-identical",
                        ))
                    break
        if is_duplicate:
            removed += 1
            continue

        exact_seen[exact_key] = len(unique)
        exact_seen[sorted_key] = len(unique)
        index.setdefault(numbers, []).append((stem_key, items_key, len(unique)))
        unique.append(question)

    return unique, removed


# --------------------------------------------------------------------------- #
# Orchestration                                                               #
# --------------------------------------------------------------------------- #
ProgressCallback = Callable[[int, int, str], None]


def _numbering_notes(questions: Sequence[Question]) -> List[str]:
    """Spot gaps and repeats in a file's question numbers: a hint that a question was merged,
    dropped or that the file restarts its numbering (several sets in one file)."""
    numbers = [q.source_no for q in questions if q.source_no]
    if len(numbers) < 5:
        return []
    notes: List[str] = []
    counts = Counter(numbers)
    repeated = sorted(n for n, c in counts.items() if c > 1)
    missing = [n for n in range(1, max(numbers) + 1) if n not in counts]
    if missing and len(missing) <= max(10, len(numbers) // 4):
        shown = ", ".join(map(str, missing[:15])) + (" …" if len(missing) > 15 else "")
        notes.append(f"question number(s) {shown} not found: check that nothing was merged or dropped")
    if repeated:
        shown = ", ".join(map(str, repeated[:15])) + (" …" if len(repeated) > 15 else "")
        notes.append(f"number(s) {shown} appear more than once (the file may restart its numbering)")
    return notes


def parse_grouped(
    groups: Sequence[Tuple[str, Sequence[Tuple[str, bytes]]]],
    progress: Optional[ProgressCallback] = None,
    answer_keys: Optional[Sequence[Tuple[str, str, bytes]]] = None,
) -> ParseReport:
    """Parse files uploaded in blocks into one de-duplicated pool.

    Every question is tagged with the block it came from (``Question.difficulty`` holds the
    block name). Duplicates are removed across all blocks; when the same question is in two
    blocks, the copy from the block listed first is kept.

    Args:
        groups: ``(block name, [(file name, bytes), ...])`` pairs, e.g. ``("Block 1", files)``.
        progress: Optional callback ``(index, total, label)`` for UI updates.
        answer_keys: Optional ``(bank label, key file name, key bytes)`` triples. The bank
            label is the question file's ``"Block 1: name.pdf"`` style label.
    """
    report = ParseReport()
    pooled: List[Question] = []
    total = sum(len(files) for _, files in groups)
    index = 0

    for difficulty, files in groups:
        for name, data in files:
            label = f"{difficulty}: {name}" if difficulty else name
            if progress:
                progress(index, total, label)
            index += 1
            stats = SourceStats(name=label)
            try:
                lines = read_file(name, data)
                questions, noise = extract_questions(lines, source=label)
            except ReadError as exc:
                stats.error = str(exc)
            except Exception as exc:  # never let one bad file crash the whole upload
                stats.error = f"Unexpected error while parsing: {exc.__class__.__name__}: {exc}"
            else:
                for question in questions:
                    question.difficulty = difficulty
                stats.extracted = len(questions)
                stats.notes = _numbering_notes(questions)
                stats.noise_lines_removed = noise
                pooled.extend(questions)
            report.sources.append(stats)

    report.key_notes, report.key_checks = apply_answer_keys(pooled, answer_keys or [])
    records: List[DuplicateRecord] = []
    unique, removed = dedupe(pooled, records)
    for uid, question in enumerate(unique, start=1):
        question.uid = uid
    for offset, record in enumerate(records, start=len(unique) + 1):
        record.removed.uid = offset  # a left-out copy gets an id too, so the user can take it back
    report.questions = unique
    report.duplicates = records
    report.duplicates_removed = removed
    return report


def parse_sources(
    files: Sequence[Tuple[str, bytes]],
    progress: Optional[ProgressCallback] = None,
) -> ParseReport:
    """Parse uploaded files that have no difficulty folder into one de-duplicated pool."""
    return parse_grouped([("", list(files))], progress=progress)
