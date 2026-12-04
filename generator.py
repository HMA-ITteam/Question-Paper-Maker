"""Paper generation: capacity validation, disjoint random sampling and invariant checks.

Guarantees enforced here (not just assumed):

* **Strict disjoint sets** - no question appears in more than one set, unless the
  caller allows repeats because the pool is too small for that (see below).
* **Unique openings** - no two papers share their first question, or their first
  two questions in sequence. This also holds when repeats are allowed.
* **Repeats (optional)** - with ``allow_repeats`` a small pool is reused: every set
  still gets its own shuffle, never holds the same question twice, and starts with a
  question no other set starts with.
* **In order (optional)** - with ``sequential`` Set A gets the first questions of each block
  in document order (laid out block by block), Set B the next ones, and so on. When a block runs
  out, the chunks of the blocks are recombined and shuffled (a combination is never used twice);
  when nothing new is left, questions are picked at random. A set never holds a question twice
  and no two sets start with the same question.
* **Capacity** - generation is refused with an exact deficit if the pool is too small.
* **Randomness** - ``random.SystemRandom`` (OS entropy) drives both the selection
  and the in-set ordering. Pass a ``random.Random`` instance only for tests.
"""

from __future__ import annotations

import itertools
import random
from collections import deque
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple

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
    """Capacity of one block's pool for the chosen number of questions per set."""

    difficulty: str
    available: int
    per_set: int
    sets: int
    allow_repeats: bool = False

    @property
    def required(self) -> int:
        """Questions this block must supply. With repeats a set only needs enough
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
    """Compare each block's required questions (quota x sets) with its pool."""
    return [
        SplitCapacity(difficulty=name, available=len(pools.get(name, ())), per_set=quotas.get(name, 0),
                      sets=sets, allow_repeats=allow_repeats)
        for name in quotas
    ]


def split_error_message(capacities: Sequence[SplitCapacity]) -> Optional[str]:
    """A clear, actionable message listing every block that is short, or ``None``."""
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
            + ". Reduce the questions taken from that block per set or add more questions to that block."
        )
    lines = [
        f"{c.difficulty}: need {c.required} ({c.per_set} per set × {c.sets} sets) "
        f"but only {c.available} available, a shortfall of {c.deficit}"
        for c in short
    ]
    return (
        "Not enough unique questions for this split. " + "; ".join(lines)
        + ". Reduce the questions taken from that block per set, reduce the number of sets, "
        "add more questions to that block, or allow questions to repeat across sets."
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


def _deal_sequential(
    pools: Dict[str, Sequence[Question]], quotas: Dict[str, int], sets: int, rng: random.Random
) -> Tuple[List[List[Question]], List[bool]]:
    """Deal the sets in three phases and say, per set, whether it is "loose" (to be shuffled).

    1. **In order.** Every block is cut into chunks of its per-set count, in document order. Set A
       takes the first chunk of every block, Set B the next chunk, and so on. Such a set is laid out
       block by block and is not loose.
    2. **A block runs out.** The blocks that still have an unused chunk go on in order; a block with
       none left contributes a chunk an earlier set already used, so the chunks of the blocks are
       recombined (a combination of chunks is never used twice). These sets are loose.
    3. **Nothing new left.** Every block is sampled at random (never the same question twice in a
       set, and not the same set of questions as an earlier set when that can be avoided).
    """
    names = [name for name, count in quotas.items() if count > 0]
    chunks = {name: [list(pools[name][i * quotas[name]:(i + 1) * quotas[name]])
                     for i in range(len(pools[name]) // quotas[name])] for name in names}
    cursor = {name: 0 for name in names}
    used_combos: set = set()
    used_sets: set = set()
    buckets: List[List[Question]] = []
    loose: List[bool] = []
    for _ in range(sets):
        fresh = [n for n in names if cursor[n] < len(chunks[n])]
        stale = [n for n in names if n not in fresh]
        options = [range(len(chunks[n])) for n in stale]
        total = 1
        for option in options:
            total *= len(option)
        if total <= 4000:
            candidates = [list(c) for c in itertools.product(*options)]
            rng.shuffle(candidates)
        else:  # too many combinations to list: random ones are as good
            candidates = [[rng.randrange(len(o)) for o in options] for _ in range(300)]
        pick = None
        for combo in candidates:
            index = {n: cursor[n] for n in fresh}
            index.update(zip(stale, combo))
            key = tuple(index[n] for n in names)
            if key not in used_combos:
                pick = (index, key)
                break
        if pick is not None:
            index, key = pick
            used_combos.add(key)
            for n in fresh:
                cursor[n] += 1
            bucket = [q for n in names for q in chunks[n][index[n]]]
            loose.append(bool(stale))
        else:  # phase 3: random
            for _try in range(200):
                bucket = [q for n in names for q in rng.sample(list(pools[n]), quotas[n])]
                if frozenset(q.uid for q in bucket) not in used_sets:
                    break
            loose.append(True)
        used_sets.add(frozenset(q.uid for q in bucket))
        buckets.append(bucket)
    return buckets, loose


def _shuffle_bucket(bucket: List[Question], rng: random.Random, blockwise: bool) -> None:
    """Shuffle one paper. Block-wise: the questions of a block stay together (shuffled inside the
    block) and the blocks come in a random order; otherwise every question is shuffled freely."""
    if not blockwise:
        rng.shuffle(bucket)
        return
    groups: Dict[str, List[Question]] = {}
    for question in bucket:
        groups.setdefault(question.difficulty, []).append(question)
    order = list(groups)
    rng.shuffle(order)
    bucket[:] = []
    for name in order:
        rng.shuffle(groups[name])
        bucket.extend(groups[name])


def _move_to_front(bucket: List[Question], question: Question, blockwise: bool) -> None:
    """Make ``question`` the first of the paper. Block-wise, its whole block comes first, so blocks stay together."""
    if blockwise:
        same = [q for q in bucket if q.difficulty == question.difficulty and q is not question]
        rest = [q for q in bucket if q.difficulty != question.difficulty]
        bucket[:] = [question] + same + rest
    else:
        position = next(i for i, q in enumerate(bucket) if q is question)
        bucket.insert(0, bucket.pop(position))


def _make_papers_differ(papers: Sequence[Paper], rng: random.Random, blockwise: bool) -> None:
    """Reshuffle (keeping the opening question) any paper whose question order equals an earlier paper's."""
    seen = set()
    for paper in papers:
        order = tuple(q.uid for q in paper.questions)
        for _ in range(200):
            if order not in seen or len(paper.questions) < 3:
                break
            first = paper.questions[0]
            _shuffle_bucket(paper.questions, rng, blockwise)
            _move_to_front(paper.questions, first, blockwise)
            order = tuple(q.uid for q in paper.questions)
        seen.add(order)


def _assign_distinct_openings(
    buckets: List[List[Question]], rng: random.Random, forbidden: Optional[set] = None,
    blockwise: bool = False,
) -> None:
    """Move a question to the front of every bucket so that no two buckets start the same.

    This is a bipartite matching (sets to questions) found with augmenting paths, so it
    succeeds whenever any such assignment exists.
    """
    forbidden = forbidden or set()  # openings already taken by sets that are not being shuffled
    owner: Dict[int, int] = {}  # question uid -> index of the set that opens with it
    opening: Dict[int, Question] = {}

    def place(index: int, seen: set) -> bool:
        candidates = list(buckets[index])
        rng.shuffle(candidates)
        for question in candidates:
            if question.uid in seen or question.uid in forbidden:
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
        _move_to_front(buckets[index], question, blockwise)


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
    sequential: bool = False,
    shuffle_order: bool = False,
    avoid_openings: Optional[set] = None,
    blockwise: bool = False,
) -> List[Paper]:
    """Create sets that each contain ``quotas[b]`` questions of every block ``b`` (``Question.difficulty`` holds the block name).

    Each block is sampled separately from its own pool, so every set gets the
    requested mix. Pools are disjoint by construction (one question belongs to one
    block), so by default the sets never repeat a question.

    With ``allow_repeats`` a block whose pool is too small for that is reused: its
    questions are shuffled and dealt again, a set never gets the same question twice, and
    other blocks are still dealt without repeats. Every set is shuffled and no two
    sets start with the same question, in both modes.

    With ``sequential`` the pools are used in the order given: Set A takes the first questions of
    each block, Set B the next, and so on, and a set keeps that order (block order as given).
    Once a block's pool is used up the remaining slots are random (this implies
    reuse); such sets are shuffled and still start with a question no other set starts with.
    With ``shuffle_order`` as well, the questions are still *taken* in order, but every paper is
    then shuffled (so questions of any block can come first) and no two papers start alike.
    With ``blockwise`` the shuffle keeps each block's questions together and only mixes the order of
    the blocks (and the questions inside each block).

    Raises:
        GenerationError: If a pool is too small or an invariant check fails.
    """
    allow_repeats = allow_repeats or sequential
    if not (1 <= sets <= MAX_SETS):
        raise GenerationError(f"Sets must be between 1 and {MAX_SETS}.")
    if any(count < 0 for count in quotas.values()) or sum(quotas.values()) < 1:
        raise GenerationError("The blocks must supply at least one question per set.")
    capacities = check_split_capacity(pools, quotas, sets, allow_repeats)
    message = split_error_message(capacities)
    if message:
        raise GenerationError(message)
    if allow_repeats:
        message = openings_error_message(pools, quotas, sets)
        if message:
            raise GenerationError(message)

    rng = rng or random.SystemRandom()
    avoid = set(avoid_openings or ())  # openings other papers (of earlier posts) already use
    buckets: List[List[Question]] = [[] for _ in range(sets)]
    reused = False
    shuffled_sets = [False] * sets  # sets that contain randomly picked questions (sequential mode)
    if sequential:
        buckets, shuffled_sets = _deal_sequential(pools, quotas, sets, rng)
        reused = any(shuffled_sets)
    for difficulty, count in quotas.items():
        if count == 0 or sequential:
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

    if sequential:
        # Sets made only of in-order chunks keep their order; the others are arranged by the shuffle.
        if shuffle_order:
            shuffled_sets = [True] * sets
        # a set that would open with a question an earlier post's paper opens with is shuffled too
        shuffled_sets = [mixed or bool(bucket and bucket[0].uid in avoid) for bucket, mixed in zip(buckets, shuffled_sets)]
        taken = {bucket[0].uid for bucket, mixed in zip(buckets, shuffled_sets) if not mixed and bucket}
        taken |= avoid
        loose = [bucket for bucket, mixed in zip(buckets, shuffled_sets) if mixed]
        for bucket in loose:
            _shuffle_bucket(bucket, rng, blockwise)
        if loose:
            _assign_distinct_openings(loose, rng, forbidden=taken, blockwise=blockwise)
    else:
        for bucket in buckets:
            _shuffle_bucket(bucket, rng, blockwise)  # mix the blocks within each paper
        if reused or avoid:
            _assign_distinct_openings(buckets, rng, forbidden=avoid, blockwise=blockwise)

    papers = [Paper(label=label, questions=bucket)
              for label, bucket in zip(set_labels(sets, label_style), buckets)]
    if reused:
        verify_no_repeat_within_sets(papers)
    else:
        verify_disjoint(papers)
    verify_unique_openings(papers)
    return papers


# --------------------------------------------------------------------------- #
# Several exam posts from one pool                                            #
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class PostPlan:
    """What to generate for one exam post: its number of sets and the questions taken from each block."""

    name: str
    sets: int
    quotas: Dict[str, int]


def check_posts(
    pools: Dict[str, Sequence[Question]], plans: Sequence[PostPlan], allow_repeats: bool = False
) -> List[Tuple[PostPlan, List[SplitCapacity], Optional[str], Dict[str, int]]]:
    """Capacity of every post, one after the other.

    A post takes questions no earlier post has used; when a block has too few of those left it is
    topped up at random with questions earlier posts used (never twice in one paper). Returns
    ``(plan, capacities, error message or None, {block: questions reused from earlier posts})``.
    """
    fresh = {name: len(pool) for name, pool in pools.items()}  # questions no post has used yet
    result = []
    for plan in plans:
        capacities = check_split_capacity(pools, plan.quotas, plan.sets, allow_repeats)
        message = split_error_message(capacities)
        if not message and allow_repeats and sum(plan.quotas.values()) >= 1:
            message = openings_error_message(pools, plan.quotas, plan.sets)
        reused: Dict[str, int] = {}
        for name, count in plan.quotas.items():
            unique = min(len(pools.get(name, ())), plan.sets * count)  # different questions this post needs
            reused[name] = max(0, unique - fresh.get(name, 0))
            fresh[name] = max(0, fresh.get(name, 0) - unique)
        result.append((plan, capacities, message, reused))
    return result


def generate_posts(
    pools: Dict[str, Sequence[Question]],
    plans: Sequence[PostPlan],
    label_style: str = "letters",
    rng: Optional[random.Random] = None,
    allow_repeats: bool = False,
    sequential: bool = False,
    shuffle_order: bool = False,
    blockwise: bool = False,
) -> List[Paper]:
    """Generate the papers of every post from the same pool.

    Posts are handled in the order given. A post takes questions no earlier post has used; if a
    block has too few of those left, it is topped up at random with questions earlier posts
    used. A paper never holds a question twice, and each paper records in ``shared_with`` which
    earlier posts also used one of its questions (the source report prints it). Papers try not to
    start with the same question as a paper of an earlier post. Each post has its own Set A, B, ...
    """
    rng = rng or random.SystemRandom()
    used_by: Dict[int, List[str]] = {}  # question uid -> posts that used it
    openings: set = set()
    papers: List[Paper] = []
    for plan in plans:
        post_pools: Dict[str, List[Question]] = {}
        for name, pool in pools.items():
            fresh = [q for q in pool if q.uid not in used_by]
            old = [q for q in pool if q.uid in used_by]
            rng.shuffle(old)
            needed = plan.sets * plan.quotas.get(name, 0)
            post_pools[name] = fresh + old[: max(0, needed - len(fresh))]
        made = None
        for avoid in (openings, None):  # a distinct opening from earlier posts is nice to have, not a must
            try:
                made = generate_papers_by_difficulty(
                    post_pools, plan.quotas, plan.sets, label_style, rng=rng, allow_repeats=allow_repeats,
                    sequential=sequential, shuffle_order=shuffle_order, avoid_openings=avoid,
                    blockwise=blockwise,
                )
                break
            except GenerationError as exc:
                if avoid is None or not openings:
                    raise GenerationError(f"{plan.name}: {exc}" if len(plans) > 1 else str(exc)) from exc
        _make_papers_differ(made, rng, blockwise)
        if len(made) != plan.sets:
            raise GenerationError(f"{plan.name}: made {len(made)} sets instead of the {plan.sets} asked for.")
        for paper in made:
            paper.post = plan.name
            paper.shared_with = {q.uid: list(used_by[q.uid]) for q in paper.questions if q.uid in used_by}
            openings.add(paper.questions[0].uid)
        for paper in made:
            for q in paper.questions:
                if plan.name not in used_by.setdefault(q.uid, []):
                    used_by[q.uid].append(plan.name)
        papers.extend(made)
    return papers
