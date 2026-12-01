"""Answer keys: read an uploaded key and attach the answers to the questions it belongs to.

A key is matched to a question bank by question number: "12. B" in the key is the answer
of the question that is numbered 12 in the bank (``Question.source_no``). Accepted layouts:

* one answer per line: ``1. B``, ``Q2: C``, ``3) (d)``, ``4 - 2`` (options 1-4 for A-D)
* several per line: ``1-A  2-B  3-C`` or ``1 A 2 B 3 C``
* a two-column table (Word, Excel, CSV): question number, answer
* a plain list of answers with no numbers (``A``, ``C``, ``B`` ... counted from 1)

Files: ``.txt .csv .xlsx .docx .pdf``.
"""

from __future__ import annotations

import io
import os
import re
from collections import Counter
from typing import Dict, List, Sequence, Tuple

from models import KeyCheck, Question, normalize_answer
from readers import ReadError, _decode_text

# "12. B", "Q.12 - (c)", "12) Ans: d", "12 -> 3". Digits cannot run on ("2024" is not 202 + 4).
_PAIR_RE = re.compile(
    r"(?<![\w.])(?:Q(?:ue(?:s(?:tion)?)?)?\.?\s*)?(\d{1,3})(?!\d)\s*(?:[.):\-–—=:]|->|→)*\s*"
    r"(?:(?:ans(?:wer)?|correct(?:\s+(?:option|answer))?)\s*[.:\-–—=]*\s*)?"
    r"\(?\s*([A-Ea-e1-5])\s*\)?(?![\w])",
    re.IGNORECASE,
)
_LONE_ANSWER_RE = re.compile(r"^\(?\s*([A-Ea-e1-5])\s*\)?[.)]?$")


class AnswerKey:
    """The answers read from one key file."""

    def __init__(self, name: str, answers: Dict[int, str], repeated: Sequence[int]):
        self.name = name
        self.answers = answers  # question number -> "A".."E"
        self.repeated = list(repeated)  # numbers that the key gives more than once (first one is kept)


def _lines_of(name: str, data: bytes) -> List[str]:
    ext = os.path.splitext(name)[1].lower()
    if ext == ".txt":
        return _decode_text(data).splitlines()
    if ext == ".csv":
        import csv

        text = _decode_text(data)
        return [" ".join(cell for cell in row if cell.strip()) for row in csv.reader(io.StringIO(text))]
    if ext == ".xlsx":
        import pandas as pd

        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=str,
                               keep_default_na=False, engine="openpyxl")
        return [" ".join(str(c).strip() for c in row if str(c).strip())
                for frame in sheets.values() for row in frame.values.tolist()]
    if ext == ".docx":
        from docx import Document
        from docx.oxml.ns import qn
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        doc = Document(io.BytesIO(data))
        lines: List[str] = []
        for child in doc.element.body.iterchildren():
            if child.tag == qn("w:p"):
                lines.extend((Paragraph(child, doc).text or "").splitlines())
            elif child.tag == qn("w:tbl"):
                for row in Table(child, doc).rows:
                    seen, cells = set(), []
                    for cell in row.cells:
                        if id(cell._tc) not in seen:
                            seen.add(id(cell._tc))
                            cells.append(cell.text.strip())
                    lines.append(" ".join(c for c in cells if c))
        # The key may be a Word/Excel object embedded in the page (it then shows as a picture).
        import zipfile

        with zipfile.ZipFile(io.BytesIO(data)) as package:
            for member in package.namelist():
                if member.startswith("word/embeddings/") and member.lower().endswith((".docx", ".xlsx")):
                    try:
                        lines.extend(_lines_of(member, package.read(member)))
                    except Exception:
                        continue
        return lines
    if ext == ".pdf":
        import pdfplumber

        lines = []
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
        return lines
    raise ReadError(f"Unsupported answer key type '{ext or 'none'}'.")


def parse_answer_key(name: str, data: bytes) -> AnswerKey:
    """Read an answer key file. Raises :class:`ReadError` if nothing usable is found."""
    if not data:
        raise ReadError("The answer key file is empty (0 bytes).")
    try:
        raw_lines = _lines_of(name, data)
    except ReadError:
        raise
    except Exception as exc:
        raise ReadError("Could not read this answer key. It may be corrupted or password-protected.") from exc

    answers: Dict[int, str] = {}
    repeated: List[int] = []
    for line in raw_lines:
        for match in _PAIR_RE.finditer(line):
            number, answer = int(match.group(1)), normalize_answer(match.group(2))
            if not answer or number < 1:
                continue
            if number in answers:
                repeated.append(number)
            else:
                answers[number] = answer

    if not answers:  # a bare list of answers: A, C, B ... counted from question 1
        lone = [normalize_answer(m.group(1)) for m in (_LONE_ANSWER_RE.match(l.strip()) for l in raw_lines) if m]
        answers = {i: a for i, a in enumerate(lone, start=1) if a}
    if not answers:
        raise ReadError("No answers were found. Use lines such as '1. B', '2-C' or a table of question number and answer.")
    return AnswerKey(name, answers, repeated)


_KEY_WORDS_RE = re.compile(r"\b(?:answer|answers|ans|key|keys|solution|solutions|qp|paper)\b|[_\-.()]+", re.IGNORECASE)
# Words in a file name that say which difficulty folder it belongs to.
_LEVEL_WORDS = {
    "Easy": {"easy", "low", "basic", "simple", "beginner", "lower"},
    "Medium": {"medium", "moderate", "standard", "mid", "average", "intermediate"},
    "Hard": {"hard", "high", "difficult", "advanced", "tough", "higher"},
}


def _name_stem(name: str) -> str:
    return _KEY_WORDS_RE.sub(" ", os.path.splitext(name)[0]).strip().lower()


def _level_of(words: set) -> str:
    for level, vocabulary in _LEVEL_WORDS.items():
        if words & vocabulary:
            return level
    return ""


def key_match_scores(key_name: str, bank_labels: Sequence[str]) -> List[float]:
    """How well a key's file name fits each bank (0-130): similar words, and the same difficulty."""
    from rapidfuzz import fuzz

    wanted = _name_stem(key_name)
    key_level = _level_of(set(wanted.split()))
    scores = []
    for label in bank_labels:
        folder, _, name = label.partition(": ")
        bank = _name_stem(name)
        score = 0.6 * fuzz.token_set_ratio(wanted, bank) + 0.4 * fuzz.ratio(wanted, bank)
        bank_level = folder if folder in _LEVEL_WORDS else ""
        bank_level = _level_of(set(bank.split())) or bank_level
        if key_level and bank_level:
            score += 30 if key_level == bank_level else -20
        scores.append(score)
    return scores


def guess_key_targets(key_names: Sequence[str], bank_labels: Sequence[str]) -> List[int]:
    """For each key, the index of the bank it most likely belongs to.

    Keys are matched to banks one-to-one wherever possible (best pairs first), so two keys
    with similar names do not both land on the same bank.
    """
    if not bank_labels:
        return [0] * len(key_names)
    table = [key_match_scores(name, bank_labels) for name in key_names]
    pairs = sorted(((table[k][b], k, b) for k in range(len(key_names)) for b in range(len(bank_labels))), reverse=True)
    chosen: Dict[int, int] = {}
    used: set = set()
    for _, k, b in pairs:
        if k not in chosen and b not in used:
            chosen[k] = b
            used.add(b)
    for k in range(len(key_names)):  # more keys than banks: take the best fit even if it is shared
        if k not in chosen:
            chosen[k] = max(range(len(bank_labels)), key=lambda b: table[k][b])
    return [chosen[k] for k in range(len(key_names))]


def guess_key_target(key_name: str, bank_labels: Sequence[str]) -> int:
    """Index of the question bank whose file name looks most like the key's ("paper1_key.pdf" -> "paper1.pdf")."""
    return guess_key_targets([key_name], bank_labels)[0]


def apply_answer_keys(
    questions: Sequence[Question],
    keys: Sequence[Tuple[str, str, bytes]],
) -> Tuple[List[str], List[KeyCheck]]:
    """Attach key answers to questions and verify every key against its bank.

    Args:
        questions: Parsed questions (``source`` is the bank's label, e.g. ``"Easy: bank.pdf"``).
        keys: ``(label of the bank the key belongs to, key file name, key bytes)``.

    Returns:
        (messages, checks): one message and one :class:`KeyCheck` per key, for the audit screen.
        An answer from a key replaces one read from the question bank itself. A key counts as
        correct only when it has exactly one answer for every question of its bank; otherwise
        the check says what is off and names a better-fitting bank when there is one.
    """
    notes: List[str] = []
    checks: List[KeyCheck] = []
    keys_per_bank = Counter(target for target, _, _ in keys)
    banks = sorted({q.source for q in questions})
    for target, key_name, data in keys:
        try:
            key = parse_answer_key(key_name, data)
        except ReadError as exc:
            notes.append(f"⚠ {key_name}: {exc}")
            checks.append(KeyCheck(key_name=key_name, target=target, message=str(exc)))
            continue
        bank = [q for q in questions if q.source == target]
        matched = 0
        for question in bank:
            answer = key.answers.get(question.source_no)
            if answer:
                question.answer = answer
                matched += 1
                if question.kind == "mcq" and "ABCDE".index(answer) >= len(question.items):
                    note = f"key answer {answer} but only {len(question.items)} options"
                    if note not in question.flags:
                        question.flags.append(note)
        known = {q.source_no for q in bank}
        unmatched = sorted(n for n in key.answers if n not in known)

        def fit(numbers: set) -> int:
            """Answers that land on a question, minus questions left without one, minus key numbers left over."""
            hit = sum(1 for n in key.answers if n in numbers)
            return hit - (len(numbers) - hit) - (len(key.answers) - hit)

        suggestion, best = "", fit(known)
        for other in banks:
            if other == target:
                continue
            score = fit({q.source_no for q in questions if q.source == other})
            if score > best:  # clearly a better fit than the file it was assigned to
                suggestion, best = other, score

        problems: List[str] = []
        if not bank:
            problems.append("the assigned bank has no questions in the pool")
        if matched < len(bank):
            problems.append(f"{len(bank) - matched} question(s) of the bank got no answer")
        if unmatched:
            shown = ", ".join(map(str, unmatched[:10])) + (" …" if len(unmatched) > 10 else "")
            problems.append(f"{len(unmatched)} key number(s) have no question in the bank ({shown})")
        if key.repeated:
            problems.append("the key repeats numbers " + ", ".join(map(str, sorted(set(key.repeated))[:8]))
                            + " (first answer used)")
        if keys_per_bank[target] > 1:
            problems.append("another key is also assigned to this bank")
        if suggestion:
            problems.append(f"this key fits '{suggestion}' better")
        ok = not problems
        message = f"{key_name} → {target}: {len(key.answers)} answers, {matched} of {len(bank)} questions matched"
        notes.append(("✓ " if ok else "⚠ ") + message + ("" if ok else "; " + "; ".join(problems)))
        checks.append(KeyCheck(
            key_name=key_name, target=target, answers=len(key.answers), questions=len(bank), matched=matched,
            extra=len(unmatched), suggestion=suggestion, ok=ok,
            message="all answers matched" if ok else "; ".join(problems),
        ))
    return notes, checks
