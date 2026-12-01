"""Paper generation: capacity validation, disjoint random sampling and invariant checks.

Guarantees enforced here (not just assumed):

* **Strict disjoint sets** - no question appears in more than one set, unless the
  caller allows repeats because the pool is too small for that (see below).
* **Unique openings** - no two papers share their first question, or their first
  two questions in sequence. This also holds when repeats are allowed.
* **Repeats (optional)** - with ``allow_repeats`` a small pool is reused: every set
  still gets its own shuffle, never holds the same question twice, and starts with a
  question no other set starts with.
* **Capacity** - generation is refused with an exact deficit if the pool is too small.
* **Randomness** - ``random.SystemRandom`` (OS entropy) drives both the selection
  and the in-set ordering. Pass a ``random.Random`` instance only for tests.
"""

from __future__ import annotations

import random
from collections import deque
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence

from models import Paper, Question

MAX_SETS = 500
MAX_PER_SET = 2000


class GenerationError(Exception):
    """Raised when a generation request violates a constraint."""


@dataclass(frozen=True)
class CapacityReport:
    """Result of comparing the requested paper layout with the available pool."""

    available: int
    sets: int
    per_set: int

    @property
    def required(self) -> int:
        return self.sets * self.per_set

    @property
    def deficit(self) -> int:
        return max(0, self.required - self.available)

    @property
    def feasible(self) -> bool:
        return self.sets >= 1 and self.per_set >= 1 and self.deficit == 0

    @property
    def utilization_pct(self) -> float:
        """Share of the unique pool the request consumes. Above 100% means infeasible."""
        if self.available == 0:
            return 0.0
        return 100.0 * self.required / self.available

    @property
    def max_sets_for_per_set(self) -> int:
        return self.available // self.per_set if self.per_set else 0

    @property
    def max_per_set_for_sets(self) -> int:
        return self.available // self.sets if self.sets else 0

    def error_message(self) -> Optional[str]:
        """A clear, actionable message when the request is infeasible, else ``None``."""
        if self.sets < 1 or self.per_set < 1:
            return "Number of sets and questions per set must both be at least 1."
        if self.feasible:
            return None
        return (
            f"Not enough unique questions. You need {self.required} "
            f"({self.sets} sets × {self.per_set} questions) but only {self.available} are available "
            f"in the pool, a deficit of {self.deficit} question(s). "
            f"Either reduce to at most {self.max_sets_for_per_set} set(s) at {self.per_set} "
            f"question(s) each, reduce to at most {self.max_per_set_for_sets} question(s) per set "
            f"across {self.sets} set(s), or upload at least {self.deficit} more unique question(s)."
        )


def option_problem(question: Question, required: int) -> Optional[str]:
    """Why a question cannot be used when every question must have ``required`` options, else ``None``."""
    if question.kind != "mcq":
        return f"not a multiple-choice question (this exam needs {required} options)"
    if len(question.items) != required:
        return f"has {len(question.items)} options (this exam needs {required})"
    return None


def most_common_option_count(questions: Sequence[Question]) -> int:
    """4 or 5, whichever is more common among the multiple-choice questions (4 if there are none)."""
    fours = sum(1 for q in questions if q.kind == "mcq" and len(q.items) == 4)
    fives = sum(1 for q in questions if q.kind == "mcq" and len(q.items) == 5)
    return 5 if fives > fours else 4


def check_capacity(available: int, sets: int, per_set: int) -> CapacityReport:
    """Build a :class:`CapacityReport` for the requested layout."""
    return CapacityReport(available=available, sets=sets, per_set=per_set)


def set_labels(count: int, style: str = "letters") -> List[str]:
    """Return the set identifiers, e.g. ``["Set A", "Set B"]`` or ``["Set 1", "Set 2"]``.

    ``style="letters"`` falls back to numbers beyond 26 sets, because letters run out.
    """
    if style == "letters" and count <= 26:
        return [f"Set {chr(ord('A') + i)}" for i in range(count)]
    return [f"Set {i + 1}" for i in range(count)]


def generate_papers(
    pool: Sequence[Question],
    sets: int,
    per_set: int,
    label_style: str = "letters",
    rng: Optional[random.Random] = None,
) -> List[Paper]:
    """Create ``sets`` disjoint, randomly ordered papers of ``per_set`` questions each.

    Raises:
        GenerationError: If the request is infeasible or an invariant check fails.
    """
    if not (1 <= sets <= MAX_SETS and 1 <= per_set <= MAX_PER_SET):
        raise GenerationError(
            f"Sets must be between 1 and {MAX_SETS}, and questions per set between 1 and {MAX_PER_SET}."
        )

    capacity = check_capacity(len(pool), sets, per_set)
    if not capacity.feasible:
        raise GenerationError(capacity.error_message() or "Insufficient capacity.")

    rng = rng or random.SystemRandom()

    # Shuffle the whole pool, then deal consecutive slices. Slices never overlap, so
    # the sets are disjoint by construction; the checks below verify it anyway.
    shuffled = list(pool)
    rng.shuffle(shuffled)
    chosen = shuffled[: capacity.required]

    papers: List[Paper] = []
    for index, label in enumerate(set_labels(sets, label_style)):
        chunk = chosen[index * per_set:(index + 1) * per_set]
        rng.shuffle(chunk)  # independent order per paper
        papers.append(Paper(label=label, questions=list(chunk)))

    verify_disjoint(papers)
    verify_unique_openings(papers)
    return papers


def verify_disjoint(papers: Sequence[Paper]) -> None:
    """Raise :class:`GenerationError` if any question appears in two papers."""
    seen: dict = {}
    for paper in papers:
        for question in paper.questions:
            if question.uid in seen:
                raise GenerationError(
                    f"Internal check failed: question {question.uid} appears in "
                    f"{seen[question.uid]} and {paper.label}."
                )
            seen[question.uid] = paper.label


def verify_unique_openings(papers: Sequence[Paper]) -> None:
    """Raise :class:`GenerationError` if two papers share an opening question or opening pair."""
    first_seen: dict = {}
    pair_seen: dict = {}
    for paper in papers:
        if not paper.questions:
            raise GenerationError(f"Internal check failed: {paper.label} is empty.")
        first = paper.questions[0].uid
        pair = paper.opening_uids
        if first in first_seen or pair in pair_seen:
            raise GenerationError(
                f"Internal check failed: {paper.label} opens with the same question as "
                f"{first_seen.get(first) or pair_seen.get(pair)}."
            )
        first_seen[first] = paper.label
        pair_seen[pair] = paper.label


@dataclass(frozen=True)
class SplitCapacity:
    """Capacity of one difficulty pool for a difficulty split."""

    difficulty: str
    available: int
    per_set: int
    sets: int
    allow_repeats: bool = False

    @property
    def required(self) -> int:
        """Questions this difficulty must supply. With repeats a set only needs enough
        different questions for itself, because other sets may reuse them."""
        return self.per_set if self.allow_repeats else self.per_set * self.sets

    @property
    def repeated(self) -> int:
        """How many question slots are filled by reusing a question (0 when the pool is big enough)."""
        return max(0, self.per_set * self.sets - self.available) if self.allow_repeats else 0

    @property
    def deficit(self) -> int:
        return max(0, self.required - self.available)


def check_split_capacity(
    pools: Dict[str, Sequence[Question]], quotas: Dict[str, int], sets: int, allow_repeats: bool = False
) -> List[SplitCapacity]:
    """Compare each difficulty's required questions (quota x sets) with its pool."""
    return [
        SplitCapacity(difficulty=name, available=len(pools.get(name, ())), per_set=quotas.get(name, 0),
                      sets=sets, allow_repeats=allow_repeats)
        for name in quotas
    ]


def split_error_message(capacities: Sequence[SplitCapacity]) -> Optional[str]:
    """A clear, actionable message listing every difficulty that is short, or ``None``."""
    short = [c for c in capacities if c.deficit > 0]
    if not short:
        return None
    if short[0].allow_repeats:  # even reuse cannot help: one set needs that many different questions
        lines = [
            f"{c.difficulty}: {c.per_set} per set but only {c.available} questions available"
            for c in short
        ]
        return (
            "Not enough questions even with repeats allowed, because a set cannot hold the same question twice. "
            + "; ".join(lines)
            + ". Reduce the questions from that difficulty per set or upload more questions to that folder."
        )
    lines = [
        f"{c.difficulty}: need {c.required} ({c.per_set} per set × {c.sets} sets) "
        f"but only {c.available} available, a shortfall of {c.deficit}"
        for c in short
    ]
    return (
        "Not enough unique questions for this split. " + "; ".join(lines)
        + ". Reduce the questions from that difficulty per set, reduce the number of sets, "
        "upload more questions to that folder, or allow questions to repeat across sets."
    )


def openings_error_message(pools: Dict[str, Sequence[Question]], quotas: Dict[str, int], sets: int) -> Optional[str]:
    """Each set needs a first question that no other set starts with, so there must be at
    least as many different questions as sets. Returns a message, or ``None`` if it is fine."""
    distinct = {q.uid for name, count in quotas.items() if count > 0 for q in pools.get(name, ())}
    if len(distinct) >= sets:
        return None
    return (
        f"{sets} sets need {sets} different opening questions, but only {len(distinct)} "
        f"question(s) are available for the chosen split. Reduce the number of sets or add questions."
    )


def _deal_with_repeats(pool: Sequence[Question], count: int, sets: int, rng: random.Random) -> List[List[Question]]:
    """Give each of ``sets`` sets ``count`` different questions, reusing the pool as little as needed.

    The pool is dealt like a deck: shuffled, dealt out, reshuffled when it runs out. A card that
    a set already holds is put back for the next set, so no set gets a question twice.
    """
    stream: deque = deque()
    result: List[List[Question]] = []
    for _ in range(sets):
        chosen: List[Question] = []
        held: set = set()
        put_back: List[Question] = []
        while len(chosen) < count:
            if not stream:
                fresh = list(pool)
                rng.shuffle(fresh)
                stream.extend(fresh)
            question = stream.popleft()
            if question.uid in held:
                put_back.append(question)
            else:
                chosen.append(question)
                held.add(question.uid)
        stream.extendleft(reversed(put_back))
        result.append(chosen)
    return result


def _assign_distinct_openings(buckets: List[List[Question]], rng: random.Random) -> None:
    """Move a question to the front of every bucket so that no two buckets start the same.

    This is a bipartite matching (sets to questions) found with augmenting paths, so it
    succeeds whenever any such assignment exists.
    """
    owner: Dict[int, int] = {}  # question uid -> index of the set that opens with it
    opening: Dict[int, Question] = {}

    def place(index: int, seen: set) -> bool:
        candidates = list(buckets[index])
        rng.shuffle(candidates)
        for question in candidates:
            if question.uid in seen:
                continue
            seen.add(question.uid)
            if question.uid not in owner or place(owner[question.uid], seen):
                owner[question.uid] = index
                opening[index] = question
                return True
        return False

    for index in range(len(buckets)):
        if not place(index, set()):
            raise GenerationError(
                f"Could not give every set its own opening question: {len(buckets)} sets need "
                f"{len(buckets)} different first questions. Reduce the number of sets or add questions."
            )
    for index, question in opening.items():
        position = next(i for i, q in enumerate(buckets[index]) if q is question)
        buckets[index].insert(0, buckets[index].pop(position))


def verify_no_repeat_within_sets(papers: Sequence[Paper]) -> None:
    """Raise :class:`GenerationError` if a single paper holds the same question twice."""
    for paper in papers:
        uids = [q.uid for q in paper.questions]
        if len(uids) != len(set(uids)):
            raise GenerationError(f"Internal check failed: {paper.label} contains a question twice.")


def generate_papers_by_difficulty(
    pools: Dict[str, Sequence[Question]],
    quotas: Dict[str, int],
    sets: int,
    label_style: str = "letters",
    rng: Optional[random.Random] = None,
    allow_repeats: bool = False,
) -> List[Paper]:
    """Create sets that each contain ``quotas[d]`` questions of every difficulty ``d``.

    Each difficulty is sampled separately from its own pool, so every set gets the
    requested mix. Pools are disjoint by construction (one question belongs to one
    folder), so by default the sets never repeat a question.

    With ``allow_repeats`` a difficulty whose pool is too small for that is reused: its
    questions are shuffled and dealt again, a set never gets the same question twice, and
    other difficulties are still dealt without repeats. Every set is shuffled and no two
    sets start with the same question, in both modes.

    Raises:
        GenerationError: If a pool is too small or an invariant check fails.
    """
    if not (1 <= sets <= MAX_SETS):
        raise GenerationError(f"Sets must be between 1 and {MAX_SETS}.")
    if any(count < 0 for count in quotas.values()) or sum(quotas.values()) < 1:
        raise GenerationError("The difficulty split must ask for at least one question per set.")
    capacities = check_split_capacity(pools, quotas, sets, allow_repeats)
    message = split_error_message(capacities)
    if message:
        raise GenerationError(message)
    if allow_repeats:
        message = openings_error_message(pools, quotas, sets)
        if message:
            raise GenerationError(message)

    rng = rng or random.SystemRandom()
    buckets: List[List[Question]] = [[] for _ in range(sets)]
    reused = False
    for difficulty, count in quotas.items():
        if count == 0:
            continue
        if allow_repeats and len(pools[difficulty]) < sets * count:
            reused = True
            dealt = _deal_with_repeats(pools[difficulty], count, sets, rng)
            for index in range(sets):
                buckets[index].extend(dealt[index])
            continue
        shuffled = list(pools[difficulty])
        rng.shuffle(shuffled)
        chosen = shuffled[: sets * count]
        for index in range(sets):
            buckets[index].extend(chosen[index * count:(index + 1) * count])

    for bucket in buckets:
        rng.shuffle(bucket)  # mix the difficulties within each paper
    if reused:
        _assign_distinct_openings(buckets, rng)

    papers = [Paper(label=label, questions=bucket)
              for label, bucket in zip(set_labels(sets, label_style), buckets)]
    if reused:
        verify_no_repeat_within_sets(papers)
    else:
        verify_disjoint(papers)
    verify_unique_openings(papers)
    return papers
