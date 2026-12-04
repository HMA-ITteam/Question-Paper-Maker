"""The "where did each question come from" report for a set.

The report is a plain text file, kept apart from the question paper (the paper itself
must not mention sources or sets). For one set it lists, document by document, the
question numbers that were taken, and then the paper in order, so any question can be
traced back to its place in the uploaded files.
"""

from __future__ import annotations

from collections import OrderedDict
from datetime import datetime
from typing import List

from models import Paper, PaperMeta, Question

_RULE = "-" * 72


def _number_text(question: Question) -> str:
    return str(question.source_no) if question.source_no else "?"


def _sort_key(number: str) -> tuple:
    return (0, int(number)) if number.isdigit() else (1, 0)


def build_source_report(paper: Paper, meta: PaperMeta, when: datetime | None = None) -> str:
    """Text listing, for one set, the document and question number of every question."""
    when = when or datetime.now()
    by_document: "OrderedDict[str, List[tuple]]" = OrderedDict()
    for position, question in enumerate(paper.questions, start=1):
        by_document.setdefault(question.source or "(unknown document)", []).append((position, question))

    title = f"{paper.label} - where each question was taken from"
    lines: List[str] = [title, "=" * len(title)]
    if meta.exam_name.strip():
        lines.append(f"Exam: {meta.exam_name.strip()}")
    if paper.post:
        lines.append(f"Post: {paper.post}")
    lines += [
        f"Created: {when:%Y-%m-%d %H:%M}",
        f"Questions in this set: {len(paper.questions)}",
        f"Documents used: {len(by_document)}",
        "",
        "Question numbers are the numbers printed in the uploaded document. Where a document",
        "prints no number, the question's position counted from the top of the document is used.",
        "This file is not part of the question paper.",
        "",
        "PART 1 - BY DOCUMENT",
        _RULE,
    ]
    for document, entries in sorted(by_document.items(), key=lambda item: item[0].lower()):
        numbers = sorted({_number_text(q) for _, q in entries}, key=_sort_key)
        lines.append(f"{document}  ({len(entries)} question(s))")
        lines.append("   Question numbers taken: " + ", ".join(numbers))
        lines.append("   Appear in the paper as: " + ", ".join(f"Q{pos}" for pos, _ in entries))
        lines.append("")

    lines += ["PART 2 - IN THE ORDER OF THE PAPER", _RULE]
    width = max(len(str(len(paper.questions))), 2)
    for position, question in enumerate(paper.questions, start=1):
        level = f"[{question.difficulty}] " if question.difficulty else ""
        lines.append(
            f"Paper Q{position:<{width}} <- {question.source or '(unknown document)'}, "
            f"question {_number_text(question)}  {level}".rstrip()
        )
        snippet = " ".join((question.stem or "[question is a picture]").split())
        lines.append("      " + (snippet if len(snippet) <= 90 else snippet[:87] + "..."))
        if paper.shared_with.get(question.uid):
            lines.append("      also used in the paper(s) of post: " + ", ".join(paper.shared_with[question.uid]))
        for other in question.also_in:
            lines.append(f"      same question also found (and removed) in: {other}")
    lines.append("")
    return "\n".join(lines)


def has_answers(paper: Paper) -> bool:
    """True if at least one question of the paper has a known answer."""
    return any(question.answer for question in paper.questions)


def build_answer_key(paper: Paper, meta: PaperMeta, when: datetime | None = None) -> str:
    """The answer key of one set, in the order of the paper: ``Q1: b``.

    Options are printed a., b., c. ... in their original order, so the key uses the same
    letters. A question whose answer is not known is listed as ``?``.
    """
    when = when or datetime.now()
    known = sum(1 for question in paper.questions if question.answer)
    title = f"{paper.label} - answer key"
    lines: List[str] = [title, "=" * len(title)]
    if meta.exam_name.strip():
        lines.append(f"Exam: {meta.exam_name.strip()}")
    lines += [
        f"Created: {when:%Y-%m-%d %H:%M}",
        f"Questions: {len(paper.questions)}   Answers known: {known}",
        "",
    ]
    for position, question in enumerate(paper.questions, start=1):
        if not question.answer:
            lines.append(f"Q{position}: ?   (no answer found for {question.source}, question {_number_text(question)})")
            continue
        text = f"Q{position}: {question.answer.lower()}"
        if question.items and "ABCDE".index(question.answer) >= len(question.items):
            text += f"   (check: the paper shows only {len(question.items)} options)"
        lines.append(text)
    lines.append("")
    return "\n".join(lines)
