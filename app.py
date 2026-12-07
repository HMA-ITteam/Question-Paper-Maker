"""Question Paper Maker - Streamlit front end.

Run with::

    streamlit run app.py

Workflow:
    1. Upload question banks in blocks: each block holds one or more question documents and their answer key(s).
    2. Review the extracted, de-duplicated question pool and exclude any misparsed items.
    3. Configure the posts (sets and questions per set for each), how many come from each block and the exam header.
    4. Generate disjoint, randomly ordered papers and download them as .docx or .zip.

Streamlit reruns this script on every interaction, so all expensive results
(parsed pool, generated papers, exported bytes) live in ``st.session_state``.
"""

from __future__ import annotations

import dataclasses
import hashlib
import html
import os
from pathlib import Path
from typing import Dict, List, Optional, Set

import pandas as pd
import streamlit as st

from answerkey import guess_key_targets
from exporter import (
    answer_key_filename,
    build_answer_key_docx,
    build_paper_docx,
    build_sources_txt,
    build_zip,
    paper_filename,
    downloads_dir,
    save_package,
    sources_filename,
    zip_filename,
)
from generator import (
    GenerationError,
    PostPlan,
    check_posts,
    generate_posts,
    most_common_option_count,
    option_problem,
)
from models import Paper, PaperMeta, ParseReport, Question
from parser import parse_grouped
from readers import SUPPORTED_EXTENSIONS


# --------------------------------------------------------------------------- #
# Page setup and styling                                                      #
# --------------------------------------------------------------------------- #
st.set_page_config(
    page_title="Question Paper Maker",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
:root {
    --qpm-accent: #1F3864;
    --qpm-accent-soft: #e8eefc;
    --qpm-ok: #1b5e20;
    --qpm-ok-soft: #e8f5e9;
    --qpm-border: #e3e7ef;
    --qpm-card: #ffffff;
    --qpm-muted: #5b6474;
}
@media (prefers-color-scheme: dark) {
    :root:not([data-theme="light"]) {
        --qpm-accent: #9db8f0;
        --qpm-accent-soft: #1d2a47;
        --qpm-ok: #a5d6a7;
        --qpm-ok-soft: #1c2e21;
        --qpm-border: #2c3445;
        --qpm-card: #151a24;
        --qpm-muted: #a4adbd;
    }
}
:root[data-theme="dark"] {
    --qpm-accent: #9db8f0;
    --qpm-accent-soft: #1d2a47;
    --qpm-ok: #a5d6a7;
    --qpm-ok-soft: #1c2e21;
    --qpm-border: #2c3445;
    --qpm-card: #151a24;
    --qpm-muted: #a4adbd;
}
.qpm-hero h1 { margin-bottom: 0.1rem; color: var(--qpm-accent); }
.qpm-hero p { color: var(--qpm-muted); margin-top: 0; }
.qpm-card {
    background: var(--qpm-card);
    border: 1px solid var(--qpm-border);
    border-radius: 14px;
    padding: 1rem 1.25rem;
    margin-bottom: 0.75rem;
    box-shadow: 0 1px 2px rgba(16, 24, 40, 0.04);
}
.qpm-stepper { display: flex; gap: 0.6rem; flex-wrap: wrap; margin: 0.25rem 0 1.25rem 0; }
.qpm-step {
    display: flex; align-items: center; gap: 0.45rem;
    padding: 0.4rem 0.85rem; border-radius: 999px;
    border: 1px solid var(--qpm-border); font-weight: 600; font-size: 0.85rem;
    color: var(--qpm-muted);
}
.qpm-step .qpm-num {
    display: inline-flex; align-items: center; justify-content: center;
    width: 1.35rem; height: 1.35rem; border-radius: 50%;
    border: 1px solid currentColor; font-size: 0.75rem;
}
.qpm-step.done { background: var(--qpm-ok-soft); color: var(--qpm-ok); border-color: transparent; }
.qpm-step.active { background: var(--qpm-accent-soft); color: var(--qpm-accent); border-color: var(--qpm-accent); }
.qpm-badge {
    display: inline-block; padding: 0.15rem 0.6rem; border-radius: 999px;
    background: var(--qpm-ok-soft); color: var(--qpm-ok); font-size: 0.8rem; font-weight: 600;
    margin-right: 0.35rem;
}
.qpm-set-title { font-size: 1.05rem; font-weight: 700; color: var(--qpm-accent); }
.qpm-muted { color: var(--qpm-muted); font-size: 0.9rem; }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# --------------------------------------------------------------------------- #
# Session state                                                               #
# --------------------------------------------------------------------------- #
_STATE_DEFAULTS = {
    "upload_sig": None,      # signature of the files that were last parsed
    "report": None,          # ParseReport from the last extraction
    "excluded": None,        # set of question uids excluded by the user
    "restored": None,        # uids of removed duplicates the user chose to keep after all
    "audit_version": 0,      # bumped to reset the audit table editor
    "papers": None,          # dict with generated papers and export bytes
    "blocks": [1],           # ids of the upload blocks, in order
    "next_block": 2,         # id for the next block that is added
    "block_names": None,     # names of the blocks that were extracted, in order
    "posts": [1],            # ids of the exam posts to make papers for, in order
    "next_post": 2,          # id for the next post that is added
}
for _key, _value in _STATE_DEFAULTS.items():
    st.session_state.setdefault(_key, list(_value) if isinstance(_value, list) else _value)
st.session_state.setdefault("uploader_version", 0)


def _reset_all() -> None:
    """Clear every result and give the file uploaders fresh keys so their files are dropped.

    Runs as a button callback, i.e. before the script reruns, so widget state can be changed.
    """
    for key, value in _STATE_DEFAULTS.items():
        st.session_state[key] = list(value) if isinstance(value, list) else value
    st.session_state.uploader_version += 1


def _unique_names(files) -> List[str]:
    """File names, with " (2)", " (3)" added to repeats so every bank has its own label."""
    seen: Dict[str, int] = {}
    names = []
    for f in files:
        count = seen[f.name] = seen.get(f.name, 0) + 1
        stem, dot, ext = f.name.rpartition(".")
        names.append(f.name if count == 1 else (f"{stem} ({count}).{ext}" if dot else f"{f.name} ({count})"))
    return names


def _files_signature(groups, keys=()) -> tuple:
    """Cheap signature of all uploaded files; changes when any file is added or removed."""
    return (
        tuple(
            (block, tuple((getattr(f, "file_id", None) or f.name, f.size) for f in files))
            for block, files in groups
        ),
        tuple((target, f.name, f.size) for target, f in keys),
    )


def _excluded() -> Set[int]:
    return st.session_state.excluded or set()


def _duplicates(report: ParseReport) -> list:
    """The removed-duplicate records; empty for a report made before they were recorded (stale session)."""
    return getattr(report, "duplicates", None) or []


def _restored() -> Set[int]:
    return st.session_state.restored or set()


def _all_questions(report: ParseReport) -> List[Question]:
    """The pool plus the removed duplicates the user ticked "Keep" for."""
    restored = _restored()
    return report.questions + [r.removed for r in _duplicates(report) if r.removed.uid in restored]


def _bulk_set_excluded(uids: Set[int]) -> None:
    """Button callback: replace the exclusion set and reset the audit editor."""
    st.session_state.excluded = set(uids)
    st.session_state.audit_version += 1
    st.session_state.papers = None


OPTION_CHOICES = ["4 options", "5 options", "Don't enforce"]


def _required_options() -> Optional[int]:
    """The option count every question must have (4 or 5), or ``None`` when it is not enforced."""
    choice = st.session_state.get("cfg_options", OPTION_CHOICES[0])
    return int(choice[0]) if choice[0].isdigit() else None


def _option_problems(report: Optional[ParseReport]) -> Dict[int, str]:
    """uid -> reason, for questions that cannot be used because of the mandatory option count."""
    required = _required_options()
    if report is None or required is None:
        return {}
    return {q.uid: problem for q in _all_questions(report) if (problem := option_problem(q, required))}


def _active_pool(report: Optional[ParseReport]) -> List[Question]:
    if report is None:
        return []
    excluded = _excluded()
    blocked = _option_problems(report)
    restored = _restored()
    taken_back = {}  # kept uid -> origins of its copies that were restored (no longer "removed")
    for record in _duplicates(report):
        if record.removed.uid in restored:
            taken_back.setdefault(record.kept.uid, []).append(record.removed)
    pool = []
    for q in _all_questions(report):
        if q.uid in excluded or q.uid in blocked:
            continue
        if q.uid in taken_back:  # the source report must not call a restored copy "removed"
            gone = {f"{r.source}, question {r.source_no}" if r.source_no else r.source for r in taken_back[q.uid]}
            q = dataclasses.replace(q, also_in=[o for o in q.also_in if o not in gone])
        pool.append(q)
    return pool


def _pools_by_block(active: List[Question]) -> Dict[str, List[Question]]:
    """Active questions grouped by the block they came from (blocks in upload order, empty ones too)."""
    pools: Dict[str, List[Question]] = {name: [] for name in (st.session_state.block_names or [])}
    for question in active:
        pools.setdefault(question.difficulty, []).append(question)
    return pools


def _md_escape(text: str) -> str:
    """Escape characters that Markdown would otherwise render as formatting."""
    for ch in ("\\", "`", "*", "_", "[", "]", "<", ">", "|", "#"):
        text = text.replace(ch, f"\\{ch}")
    return text


# --------------------------------------------------------------------------- #
# UI building blocks                                                          #
# --------------------------------------------------------------------------- #
def _render_stepper(states: List[str]) -> None:
    labels = ["Upload", "Audit pool", "Configure", "Export"]
    chips = []
    for number, (label, state) in enumerate(zip(labels, states), start=1):
        marker = "✓" if state == "done" else str(number)
        chips.append(
            f'<div class="qpm-step {state}"><span class="qpm-num">{marker}</span>{label}</div>'
        )
    st.markdown(f'<div class="qpm-stepper">{"".join(chips)}</div>', unsafe_allow_html=True)


def _render_sidebar() -> None:
    with st.sidebar:
        st.markdown("### How it works")
        st.markdown(
            "1. **Upload** question banks in **blocks**: each block holds one or more question documents "
            "and their **answer key**. Add as many blocks as you need.\n"
            "2. **Audit** the pool, untick anything misparsed and choose 4 or 5 options per question.\n"
            "3. **Configure** sets, questions per set and how many come from each block.\n"
            "4. **Export** each set as a Word file with its answer key and source list, or everything as a ZIP."
        )
        st.caption("Supported: " + ", ".join(SUPPORTED_EXTENSIONS))

        with st.expander("What gets removed automatically"):
            st.markdown(
                "- Page numbers and repeated running headers/footers\n"
                "- Section headings such as *Part A*, *Unit 1*, *Module 2*\n"
                "- Instructions such as *Answer all questions* or *Time: 3 hours*\n"
                "- Mark annotations such as *[5 marks]* and CO/BTL tags\n"
                "- Separator and stamp lines such as *====SET-3====Submitted on 04.11.2024====*\n"
                "- Duplicate and near-duplicate questions (≥ 92% similar), across all blocks\n"
                "- Original numbering (papers are renumbered from 1)"
            )

        st.divider()
        st.button("Start over", width="stretch", help="Clear all uploads and results",
                  on_click=_reset_all)


# --------------------------------------------------------------------------- #
# Step 1 - Upload and parse                                                   #
# --------------------------------------------------------------------------- #
def _add_block() -> None:
    """Button callback: add an empty block."""
    st.session_state.blocks = st.session_state.blocks + [st.session_state.next_block]
    st.session_state.next_block += 1


def _remove_block(block_id: int) -> None:
    """Button callback: drop a block (its widgets disappear with it)."""
    st.session_state.blocks = [b for b in st.session_state.blocks if b != block_id]


def _block_names(ids: List[int]) -> Dict[int, str]:
    """The name typed for each block, made safe and unique (it becomes part of every file label)."""
    names: Dict[int, str] = {}
    used: Set[str] = set()
    for position, block_id in enumerate(ids, start=1):
        typed = st.session_state.get(f"blk_name_{st.session_state.uploader_version}_{block_id}", "")
        name = " ".join(typed.replace(":", "-").split()) or f"Block {position}"
        candidate, count = name, 1
        while candidate.lower() in used:
            count += 1
            candidate = f"{name} ({count})"
        used.add(candidate.lower())
        names[block_id] = candidate
    return names


def _step_upload() -> None:
    st.markdown("#### 1 · Upload question banks in blocks")
    st.caption("A block holds one or more question documents and their answer key(s). Add as many blocks as you "
               "need (for example one per subject, level or source). In step 3 you choose how many questions "
               "every paper takes from each block.")

    version = st.session_state.uploader_version
    ids: List[int] = list(st.session_state.blocks)
    names = _block_names(ids)  # read from the widgets of the previous run, so the layout below can use them
    types = [ext.lstrip(".") for ext in SUPPORTED_EXTENSIONS]

    groups = []        # (block name, [uploaded files]) for blocks that have files
    named_groups = []  # (block name, [(unique file name, uploaded file)])
    key_pairs = []     # (bank label, key file)
    bank_labels: List[str] = []
    for position, block_id in enumerate(ids, start=1):
        with st.container(border=True):
            head, remove = st.columns([5, 1], vertical_alignment="bottom")
            head.text_input("Block name", value=f"Block {position}", key=f"blk_name_{version}_{block_id}")
            remove.button("🗑 Remove", key=f"blk_del_{block_id}", width="stretch", disabled=len(ids) == 1,
                          on_click=_remove_block, args=(block_id,), help="Remove this block and its files")
            name = names[block_id]
            left, right = st.columns(2)
            files = list(left.file_uploader(
                "📁 Question document(s)", type=types, accept_multiple_files=True,
                key=f"upl_{version}_{block_id}",
            ) or [])
            key_files = list(right.file_uploader(
                "🔑 Answer key(s)", type=["txt", "csv", "xlsx", "docx", "pdf"], accept_multiple_files=True,
                key=f"upl_keys_{version}_{block_id}",
                help="Lines like `1. B` or `1-B 2-C`, or a table of question number and answer. Answers printed "
                     "inside a bank (`Correct Option - 2`) are read automatically.",
            ) or [])
            pairs = list(zip(_unique_names(files), files))
            labels = [f"{name}: {file_name}" for file_name, _ in pairs]
            if files:
                groups.append((name, files))
                named_groups.append((name, pairs))
                bank_labels += labels
            if key_files and not files:
                st.warning("This block has an answer key but no question document.")
            elif key_files:
                guesses = guess_key_targets([f.name for f in key_files], labels)
                banks_id = hashlib.md5("|".join(labels).encode("utf8")).hexdigest()[:8]  # new guesses when files change
                for index, key_file in enumerate(key_files):
                    if len(labels) == 1:
                        target = labels[0]
                    else:
                        target = st.selectbox(
                            f"🔑 {key_file.name} is the answer key of",
                            labels,
                            index=guesses[index],
                            key=f"key_target_{version}_{block_id}_{banks_id}_{index}_{key_file.name}",
                        )
                    key_pairs.append((target, key_file))

    st.button("➕ Add block", on_click=_add_block, help="Add another block for more question documents")

    all_files = [f for _, files in groups for f in files]
    if not all_files:
        st.info("Upload at least one question document to begin.")
        return

    # One row per question file: which key it will get.
    by_bank: Dict[str, List[str]] = {}
    for target, key_file in key_pairs:
        by_bank.setdefault(target, []).append(key_file.name)
    with st.expander("Overview: question files and answer keys", expanded=True):
        st.dataframe(
            pd.DataFrame(
                [
                    {"Block": label.split(": ", 1)[0], "Question file": label.split(": ", 1)[1],
                     "Answer key": ", ".join(by_bank.get(label, [])) or "— none yet —"}
                    for label in bank_labels
                ]
            ),
            hide_index=True,
            width="stretch",
        )
    st.session_state.has_keys = bool(key_pairs)
    doubled = {label: names_ for label, names_ in by_bank.items() if len(names_) > 1}
    unkeyed = [label for label in bank_labels if label not in by_bank]
    if doubled:
        st.error("Two keys are assigned to the same question file: "
                 + "; ".join(f"`{label}` ← {', '.join(names_)}" for label, names_ in doubled.items())
                 + ". Give each key its own question file.")
    if unkeyed:
        st.warning(
            "**Answer key needed for:** " + ", ".join(f"`{label}`" for label in unkeyed)
            + ". Every question file needs its answer key. A file that prints its answers itself "
              "(`Correct Option - 2` under each question) is fine without one; the audit step shows "
              "which questions still have no answer."
        )

    signature = _files_signature(groups, key_pairs)
    stale = st.session_state.report is not None and signature != st.session_state.upload_sig

    counts = ", ".join(f"{name}: {len(files)}" for name, files in groups)
    total_kb = sum(f.size for f in all_files) / 1024
    st.caption(f"{len(all_files)} file(s) selected ({counts}) · {total_kb:,.1f} KB")

    if any(f.size == 0 for f in all_files):
        st.warning("One or more selected files are empty and will be reported as errors.")

    if stale:
        st.warning("The uploaded files have changed since the last extraction. Extract again to refresh the pool.")

    if st.button("Extract questions", type="primary", disabled=bool(doubled)):
        prepared = [
            (name, [(file_name, f.getvalue()) for file_name, f in pairs]) for name, pairs in named_groups
        ]
        keys = [(target, f.name, f.getvalue()) for target, f in key_pairs]
        with st.status("Reading question banks…", expanded=True) as status:

            def _progress(index: int, total: int, label: str) -> None:
                st.write(f"Reading **{_md_escape(label)}** ({index + 1} of {total})")

            try:
                report = parse_grouped(prepared, progress=_progress, answer_keys=keys)
            except Exception as exc:  # defensive: parser already isolates per-file errors
                status.update(label="Extraction failed", state="error")
                st.error(f"Unexpected error: {exc}")
                return

            status.update(
                label=f"Extracted {report.total_extracted} unique question(s) "
                      f"from {len(all_files)} file(s)",
                state="complete" if report.total_extracted else "error",
                expanded=False,
            )

        st.session_state.report = report
        st.session_state.block_names = [name for name, _ in named_groups]
        st.session_state.cfg_options = f"{most_common_option_count(report.questions)} options"
        st.session_state.upload_sig = signature
        st.session_state.excluded = set()
        st.session_state.restored = set()
        st.session_state.audit_version += 1
        st.session_state.papers = None
        st.rerun()


# --------------------------------------------------------------------------- #
# Step 2 - Audit                                                              #
# --------------------------------------------------------------------------- #
def _type_label(kind: str) -> str:
    return {"mcq": "MCQ", "subparts": "Sub-parts"}.get(kind, "Descriptive")


def _duplicates_review(report: ParseReport) -> None:
    """Show every removed duplicate beside the question it copies, with a Keep tick for each."""
    if not _duplicates(report):
        return
    restored = _restored()
    conflicts = sum(1 for r in _duplicates(report) if r.answer_conflict)
    with st.expander(f"Removed duplicates ({len(_duplicates(report))}): tick Keep to bring one back",
                     expanded=bool(conflicts)):
        st.caption(
            "Each row is a question that was left out because it matches the question named in "
            "'Duplicate of'. Answers are compared by option text, so a copy with shuffled options is "
            "still checked correctly. A ticked copy joins the pool with its own answer."
        )
        if conflicts:
            st.warning(f"{conflicts} pair(s) have different answers. Check the answer keys of both files.")

        def where(q: Question) -> str:
            return f"{q.source}" + (f", Q{q.source_no}" if q.source_no else "")

        frame = pd.DataFrame(
            [
                {
                    "Keep": r.removed.uid in restored,
                    "ID": r.removed.uid,
                    "Removed question": r.removed.display_text,
                    "From": where(r.removed),
                    "Answer": r.removed.answer or "",
                    "Duplicate of": r.kept.display_text,
                    "Kept ID": r.kept.uid,
                    "Kept from": where(r.kept),
                    "Kept answer": r.kept.answer or "",
                    "Why": f"{r.reason} ({r.similarity}%)",
                    "Answer check": ("⚠ " if r.answer_conflict else "") + r.answer_note,
                }
                for r in _duplicates(report)
            ]
        )
        edited = st.data_editor(
            frame,
            key=f"dup_editor_{st.session_state.audit_version}",
            hide_index=True,
            width="stretch",
            height=min(420, 60 + 36 * len(frame)),
            disabled=[c for c in frame.columns if c != "Keep"],
            column_config={
                "Keep": st.column_config.CheckboxColumn("Keep", width="small", help="Bring this copy back into the pool"),
                "ID": st.column_config.NumberColumn("ID", width="small"),
                "Removed question": st.column_config.TextColumn("Removed question", width="large"),
                "From": st.column_config.TextColumn("From", width="medium"),
                "Answer": st.column_config.TextColumn("Answer", width="small"),
                "Duplicate of": st.column_config.TextColumn("Duplicate of", width="large"),
                "Kept ID": st.column_config.NumberColumn("Kept ID", width="small"),
                "Kept from": st.column_config.TextColumn("Kept from", width="medium"),
                "Kept answer": st.column_config.TextColumn("Kept answer", width="small"),
                "Why": st.column_config.TextColumn("Why", width="small"),
                "Answer check": st.column_config.TextColumn("Answer check", width="medium"),
            },
        )
        new_restored = set(edited.loc[edited["Keep"].astype(bool), "ID"].astype(int).tolist())
        if new_restored != restored:
            st.session_state.restored = new_restored
            st.session_state.papers = None  # pool changed, previous papers are stale
            st.rerun()


def _step_audit() -> None:
    report: Optional[ParseReport] = st.session_state.report
    st.markdown("#### 2 · Audit the question pool")
    if report is None:
        st.caption("Extract the uploaded files to see the question pool here.")
        return

    metrics_slot = st.container()

    # Per-file outcome.
    for stat in report.sources:
        if stat.error:
            st.error(f"**{_md_escape(stat.name)}**: {stat.error}")
    if report.sources:
        kept = {s.name: [q for q in report.questions if q.source == s.name] for s in report.sources}
        summary = pd.DataFrame(
            [
                {
                    "File": s.name,
                    "Questions": s.extracted,
                    "Answers known": f"{sum(1 for q in kept[s.name] if q.answer)} of {len(kept[s.name])}",
                    "Noise removed": s.noise_lines_removed,
                    "Status": "Failed" if s.error else "OK",
                    "Check": "; ".join(s.notes),
                }
                for s in report.sources
            ]
        )
        with st.expander("Per-file summary", expanded=True):
            st.dataframe(summary, hide_index=True, width="stretch")
    if report.key_checks:
        wrong = [c for c in report.key_checks if not c.ok]
        (st.warning if wrong else st.success)(
            f"Answer keys: {len(report.key_checks) - len(wrong)} of {len(report.key_checks)} match their "
            "question file completely." + (" Check the ones marked below." if wrong else "")
        )
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "Answer key": c.key_name,
                        "Assigned to": c.target,
                        "Answers in key": c.answers,
                        "Questions in file": c.questions,
                        "Matched": c.matched,
                        "Result": ("✓ " if c.ok else "⚠ ") + c.message,
                    }
                    for c in report.key_checks
                ]
            ),
            hide_index=True,
            width="stretch",
        )

    if report.total_extracted == 0:
        st.error(
            "No questions were extracted from the uploaded files. Check that the files contain "
            "question text, or try a different format."
        )
        return

    # Every question must have the same number of options: 4 or 5.
    st.radio(
        "Options per question (mandatory for every question)",
        OPTION_CHOICES,
        horizontal=True,
        key="cfg_options",
        help="Questions that do not have exactly this many options are left out of the pool. "
             "Choose 'Don't enforce' to use questions with any number of options.",
    )
    blocked = _option_problems(report)
    if blocked:
        st.warning(f"{len(blocked)} question(s) are left out because they do not have exactly "
                   f"{_required_options()} options. The reason is shown in the table.")

    # Audit editor. Include ticks are the only editable column.
    st.caption(
        "Untick any item that is misparsed or should not appear in any paper. "
        "Flagged rows deserve a second look."
    )
    excluded = _excluded()
    frame = pd.DataFrame(
        [
            {
                "Include": q.uid not in excluded and q.uid not in blocked,
                "ID": q.uid,
                "Block": q.difficulty or "-",
                "Source": q.source,
                "No.": q.source_no or None,
                "Type": _type_label(q.kind),
                "Options": len(q.items),
                "Answer": q.answer or "",
                "Question": q.display_text,
                "Flags": "; ".join(([f"LEFT OUT: {blocked[q.uid]}"] if q.uid in blocked else []) + q.flags),
            }
            for q in report.questions
        ]
    )

    edited = st.data_editor(
        frame,
        key=f"audit_editor_{st.session_state.audit_version}_{_required_options()}",
        hide_index=True,
        width="stretch",
        height=420,
        disabled=["ID", "Block", "Source", "No.", "Type", "Options", "Answer", "Question", "Flags"],
        column_config={
            "Include": st.column_config.CheckboxColumn("Include", width="small"),
            "ID": st.column_config.NumberColumn("ID", width="small"),
            "Block": st.column_config.TextColumn("Block", width="small"),
            "Source": st.column_config.TextColumn("Source", width="medium"),
            "No.": st.column_config.NumberColumn("No.", width="small", help="Question number in its document"),
            "Type": st.column_config.TextColumn("Type", width="small"),
            "Options": st.column_config.NumberColumn("Options", width="small"),
            "Answer": st.column_config.TextColumn("Answer", width="small"),
            "Question": st.column_config.TextColumn("Question", width="large"),
            "Flags": st.column_config.TextColumn("Flags", width="medium"),
        },
    )
    editable = edited[~edited["ID"].isin(blocked)]  # left-out questions cannot be ticked back in
    new_excluded = set(editable.loc[~editable["Include"].astype(bool), "ID"].astype(int).tolist()) | (excluded & set(blocked))
    if new_excluded != excluded:
        st.session_state.excluded = new_excluded
        st.session_state.papers = None  # pool changed, previous papers are stale

    flagged = {q.uid for q in report.questions if q.flags}
    col_a, col_b, _ = st.columns([1, 1, 3])
    col_a.button("Include all", width="stretch", on_click=_bulk_set_excluded, args=(set(),))
    col_b.button("Exclude flagged", width="stretch", disabled=not flagged,
                 on_click=_bulk_set_excluded, args=(flagged,))

    _duplicates_review(report)

    active = _active_pool(report)
    pools = _pools_by_block(active)
    with metrics_slot:
        m1, m2, m3 = st.columns(3)
        m1.metric("Pool Size", len(active), help="Unique questions currently included")
        m2.metric("Duplicates removed", report.duplicates_removed - len(_restored() & {r.removed.uid for r in _duplicates(report)}),
                  help="Repeats found across all blocks and within them")
        m3.metric("Answers known", sum(1 for q in active if q.answer),
                  help="Questions in the pool that have an answer, from an answer key or from the bank itself")
        st.markdown(
            "".join(f'<span class="qpm-badge">{html.escape(name)}: {len(items)}</span>' for name, items in pools.items()),
            unsafe_allow_html=True,
        )


# --------------------------------------------------------------------------- #
# Step 3 - Configure                                                          #
# --------------------------------------------------------------------------- #
def _add_post() -> None:
    """Button callback: add another exam post."""
    st.session_state.posts = st.session_state.posts + [st.session_state.next_post]
    st.session_state.next_post += 1


def _remove_post(post_id: int) -> None:
    st.session_state.posts = [p for p in st.session_state.posts if p != post_id]
    st.session_state.papers = None


def _post_names(ids: List[int]) -> Dict[int, str]:
    """The name typed for each post, made unique (it becomes a folder and part of the file names)."""
    names: Dict[int, str] = {}
    used: Set[str] = set()
    for position, post_id in enumerate(ids, start=1):
        name = " ".join(st.session_state.get(f"post_name_{post_id}", "").split()) or f"Post {position}"
        candidate, count = name, 1
        while candidate.lower() in used:
            count += 1
            candidate = f"{name} ({count})"
        used.add(candidate.lower())
        names[post_id] = candidate
    return names


def _step_configure(active: List[Question]) -> Optional[Dict]:
    st.markdown("#### 3 · Configure papers")
    if not active:
        st.caption("Include at least one question in the audit step to configure papers.")
        return None

    left, right = st.columns([1, 1])
    with left:
        label_style = st.radio("Set identifiers", ["Set A, B, C…", "Set 1, 2, 3…"], horizontal=True,
                               key="cfg_labels")
        sequential = st.checkbox(
            "Take questions in order: Set A gets the first questions, Set B the next, and so on",
            value=True,
            key="cfg_sequential",
            help="Each block is read in document order (files in upload order). Set A takes the first questions "
                 "of each block (laid out block by block), Set B the following ones. When a block runs out, the "
                 "other blocks go on in order and the exhausted block's earlier groups are recombined and "
                 "shuffled; when nothing new is left, questions are picked at random. A set never holds a "
                 "question twice. Untick to pick every set at random.",
        )
        order_choices = ["Shuffle block by block (a block's questions stay together)", "Shuffle all questions"]
        order = st.radio(
            "How to arrange the sets made after a block runs out",
            order_choices,
            key="cfg_order",
            help="The first sets always take the questions in order, block by block. Once a block has no new "
                 "questions left, the sets are recombined from the blocks' earlier groups and shuffled: "
                 "'block by block' keeps each block's questions together and mixes the order of the blocks and "
                 "of the questions inside them; 'all questions' mixes everything. When nothing new is left the "
                 "questions are picked at random. No question repeats inside a set, no two sets are the same "
                 "and no two start with the same question. Random mode (unticked above) always shuffles.",
        )
        shuffle_order = False  # sets of unused questions stay in order; shuffling starts when a block runs out
        blockwise = order == order_choices[0]
        allow_repeats = st.checkbox(
            "Allow questions to repeat across sets when the pool is small",
            key="cfg_repeats",
            help="Every set is still shuffled, never contains the same question twice, and no two sets start "
                 "with the same question. Questions are only reused as much as the pool size forces. "
                 "Always on when questions are taken in order.",
        ) or sequential  # in order mode the pool running out always means random reuse
    with right:
        with st.expander("Exam header (optional, shared by all posts)", expanded=True):
            meta = PaperMeta(
                institution=st.text_input("Institution", value="HLL MANAGEMENT ACADEMY", key="meta_inst"),
                exam_name=st.text_input("Exam / test name", key="meta_exam"),
                subject_code=st.text_input("Subject code", key="meta_code"),
                exam_date=st.text_input("Date", key="meta_date", placeholder="e.g. 15 March 2027"),
                duration=st.text_input("Duration", value="30 Minutes", key="meta_duration",
                                       placeholder="e.g. 3 Hours"),
                max_marks=st.text_input("Maximum marks", key="meta_marks", placeholder="e.g. 100"),
            )

    # Posts: each has its own number of sets, questions per set and questions from each block.
    st.markdown("**Posts**")
    st.caption("Make papers for one exam post, or for several: every post gets its own sets and its own "
               "questions from the same pool. Unused questions are taken first, in the order listed here; when a block "
               "has none left, a later post picks questions an earlier post used, at random (never twice in "
               "one paper), and its sources file says so.")
    block_names = list(st.session_state.block_names or _pools_by_block(active))
    post_ids: List[int] = list(st.session_state.posts)
    post_names = _post_names(post_ids)
    posts: List[Dict] = []
    for position, post_id in enumerate(post_ids, start=1):
        with st.container(border=True):
            head, remove = st.columns([5, 1], vertical_alignment="bottom")
            head.text_input("Post name", value=f"Post {position}", key=f"post_name_{post_id}")
            remove.button("🗑 Remove", key=f"post_del_{post_id}", width="stretch", disabled=len(post_ids) == 1,
                          on_click=_remove_post, args=(post_id,), help="Remove this post")
            c1, c2, c3 = st.columns([1, 1, 2])
            sets = int(c1.number_input("Number of sets", min_value=1, max_value=500, value=4, step=1,
                                       key=f"cfg_sets_{post_id}"))
            per_set = int(c2.number_input("Questions per set", min_value=1, max_value=2000, value=25, step=1,
                                          key=f"cfg_per_set_{post_id}"))
            title = c3.text_input("Title on the paper (optional)", key=f"post_title_{post_id}",
                                  placeholder="Leave empty to use the exam name")
            st.markdown("Questions per set from each block")
            share, extra = divmod(per_set, max(1, len(block_names)))  # default: an even split
            split_cols = st.columns(min(len(block_names), 4) or 1)
            quotas: Dict[str, int] = {}
            for index, name in enumerate(block_names):
                with split_cols[index % len(split_cols)]:
                    quotas[name] = int(st.number_input(
                        name, min_value=0, max_value=2000, value=share + (1 if index < extra else 0), step=1,
                        key=f"cfg_split_{post_id}_{per_set}_{index}_{name}",
                    ))
        posts.append({"name": post_names[post_id], "sets": sets, "per_set": per_set,
                      "quotas": quotas, "title": title.strip()})
    st.button("➕ Add post", on_click=_add_post, help="Make papers for another exam post from the same pool")

    several = len(posts) > 1
    feasible = True
    for post in posts:
        split_total = sum(post["quotas"].values())
        if split_total != post["per_set"]:
            feasible = False
            st.error(
                f"⛔ {post['name'] + ': ' if several else ''}the blocks add up to {split_total} questions, but "
                f"there are {post['per_set']} questions per set. Make the numbers of all blocks add up to "
                f"{post['per_set']}."
            )
        if split_total < 1:
            feasible = False

    pools = _pools_by_block(active)
    checked = generator_check_posts(pools, posts, allow_repeats)
    papers_total = sum(post["sets"] for post in posts)
    m1, m2, m3 = st.columns(3)
    m1.metric("Pool Size", len(active))
    m2.metric("Posts", len(posts))
    m3.metric("Papers requested", papers_total,
              help="; ".join(f"{p['name']}: {p['sets']} sets × {p['per_set']} questions" for p in posts))

    unanswered = [q for q in active if not q.answer]
    allow_missing = False
    if unanswered:
        by_file: Dict[str, int] = {}
        for question in unanswered:
            by_file[question.source] = by_file.get(question.source, 0) + 1
        where = ", ".join(f"{count} in {name}" for name, count in by_file.items())
        allow_missing = st.checkbox(
            "Generate even though some answers are missing", key="cfg_allow_missing",
            help="The answer key will show ? for those questions.",
        )
        if allow_missing:
            st.warning(f"{len(unanswered)} question(s) in the pool have no answer ({where}). "
                       "Their answer key entries will be '?'.")
        else:
            feasible = False
            st.error(
                f"⛔ {len(unanswered)} question(s) in the pool have no answer ({where}). Upload the answer key "
                "for those files in step 1 and extract again, untick the questions in the audit table, "
                "or tick the box above."
            )

    messages = [f"{plan.name + ': ' if several else ''}{message}" for plan, _, message, _ in checked if message]
    if messages:
        feasible = False
        st.error("⛔ Generation blocked. " + " ".join(messages))
    rows = []
    for plan, capacities, _, reused_from_posts in checked:
        for c in capacities:
            row = {"Post": plan.name} if several else {}
            row.update({"Block": c.difficulty, "Available": c.available, "Per set": c.per_set})
            if several:
                row["Reused from earlier posts"] = reused_from_posts.get(c.difficulty, 0)
            if allow_repeats:
                row["Reused slots"] = c.repeated
            else:
                row.update({"Needed": c.required, "Left over": c.available - c.required})
            rows.append(row)
    if rows:
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
    reuse_total = sum(sum(r.values()) for _, _, _, r in checked)
    if several and reuse_total and not messages:
        st.info(f"{reuse_total} question(s) were already used by an earlier post and are picked again at random, "
                "because the blocks do not have enough unused questions. No paper holds a question twice, and "
                "each paper's sources file names the earlier post.")

    style = "letters" if label_style.startswith("Set A") else "numbers"
    return {
        "posts": posts,
        "label_style": style,
        "meta": meta,
        "allow_repeats": allow_repeats,
        "sequential": sequential,
        "shuffle_order": shuffle_order,
        "blockwise": blockwise,
        "feasible": feasible,
    }


def generator_check_posts(pools, posts: List[Dict], allow_repeats: bool):
    """Capacity of every post against what the posts before it leave in the pool."""
    return check_posts(pools, [PostPlan(p["name"], p["sets"], p["quotas"]) for p in posts], allow_repeats)


# --------------------------------------------------------------------------- #
# Step 4 - Generate and export                                                #
# --------------------------------------------------------------------------- #
def _config_key(config: Dict, active: List[Question]) -> tuple:
    meta: PaperMeta = config["meta"]
    return (
        tuple((p["name"], p["sets"], p["per_set"], tuple(sorted(p["quotas"].items())), p["title"])
              for p in config["posts"]),
        config["label_style"],
        config["allow_repeats"],
        config["sequential"],
        config["shuffle_order"],
        config["blockwise"],
        tuple(sorted(vars(meta).items())),
        tuple(q.uid for q in active),
    )


def _is_local_session() -> bool:
    """True when the browser runs on the same computer as the app (then its Downloads folder is this one).

    On a server (Streamlit Cloud, an office PC) the app cannot write to the visitor's Downloads folder;
    only the browser's own download can, so the server-side folder is offered to local sessions only.
    """
    try:
        host = (st.context.headers.get("Host") or "").rsplit(":", 1)[0].strip("[]").lower()
        return host in ("localhost", "127.0.0.1", "::1")
    except Exception:
        return False


def _generate(config: Dict, active: List[Question], autosave: bool = True) -> None:
    try:
        with st.spinner("Generating papers…"):
            plans = [PostPlan(p["name"], p["sets"], p["quotas"]) for p in config["posts"]]
            papers = generate_posts(
                _pools_by_block(active),
                plans,
                config["label_style"],
                allow_repeats=config["allow_repeats"],
                sequential=config["sequential"],
                shuffle_order=config["shuffle_order"],
                blockwise=config["blockwise"],
            )
            meta: PaperMeta = config["meta"]
            several = len(plans) > 1
            titles = {p["name"]: p["title"] for p in config["posts"]}
            for paper in papers:
                if titles.get(paper.post):  # this post has its own title on the paper
                    paper.meta = dataclasses.replace(meta, exam_name=titles[paper.post])
                if not several:
                    paper.post = ""  # a single post needs no folder or name in the files
            docx_files = [build_paper_docx(p, meta) for p in papers]
            source_files = [build_sources_txt(p, meta) for p in papers]
            key_files = [build_answer_key_docx(p, meta) for p in papers]
            zip_bytes = build_zip(papers, meta)
    except GenerationError as exc:
        st.error(f"⛔ {exc}")
        return
    except Exception as exc:
        st.error(f"Export failed: {exc.__class__.__name__}: {exc}")
        return

    saved, save_error = None, ""
    if autosave:  # everything at once into a folder in Downloads
        try:
            saved = save_package(papers, meta, downloads_dir())
        except Exception as exc:  # e.g. the app runs on a server without a Downloads folder
            save_error = exc.__class__.__name__  # never show the server's folder path

    st.session_state.papers = {
        "saved": saved,
        "save_error": save_error,
        "papers": papers,
        "meta": meta,
        "quotas": {p["name"] if several else "": dict(p["quotas"]) for p in config["posts"]},
        "docx": docx_files,
        "sources": source_files,
        "keys": key_files,
        "zip": zip_bytes,
        "key": _config_key(config, active),
    }


DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def _step_export(config: Optional[Dict], active: List[Question]) -> None:
    st.markdown("#### 4 · Generate and export")
    if config is None:
        return

    local = _is_local_session()
    autosave = local and st.checkbox(
        "Also save every paper, answer key and sources file to a folder in Downloads when generating",
        value=True, key="cfg_autosave",
        help="Creates Downloads/<exam>_All_Sets_<date>_<time> with one folder per set (and per post).")
    if not local:
        st.caption("Use the download buttons below: your browser saves the files in the Downloads folder of "
                   "your own computer.")
    generate_disabled = not config["feasible"] or not active
    if st.button("Generate question papers", type="primary", disabled=generate_disabled):
        _generate(config, active, autosave)

    result = st.session_state.papers
    if not result:
        return

    if result["key"] != _config_key(config, active):
        st.info("Settings or pool have changed since these papers were generated. Generate again to refresh them.")

    papers: List[Paper] = result["papers"]
    meta: PaperMeta = result["meta"]
    uses: Dict[int, int] = {}
    for paper in papers:
        for question in paper.questions:
            uses[question.uid] = uses.get(question.uid, 0) + 1
    reused = sum(1 for count in uses.values() if count > 1)
    several = any(p.post for p in papers)
    # Papers of one post must start differently; posts never share questions, so this holds overall.
    first_questions = len({paper.questions[0].uid for paper in papers})
    st.markdown(
        ('<span class="qpm-badge">✓ Disjoint sets</span>' if not reused else
         f'<span class="qpm-badge">↻ {reused} question(s) used in more than one set</span>')
        + (f'<span class="qpm-badge">✓ {first_questions} different opening questions</span>')
        + '<span class="qpm-badge">✓ Block split met</span>',
        unsafe_allow_html=True,
    )
    made: Dict[str, int] = {}
    for paper in papers:
        made[paper.post or config["posts"][0]["name"]] = made.get(paper.post or config["posts"][0]["name"], 0) + 1
    st.caption("Sets generated: " + " · ".join(
        f"{p['name']}: {made.get(p['name'], 0)} of {p['sets']}" for p in config["posts"]
    ) + ". This list shows the settings as they are now; if they differ from the generated papers, "
        "press Generate again.")
    st.download_button(
        "⬇ Download all sets (.zip)",
        data=result["zip"],
        file_name=zip_filename(meta),
        mime="application/zip",
        type="primary",
        key="dl_zip",
        on_click="ignore",  # a click must not rerun the page while the browser is still fetching the file
    )
    if local:
        if result.get("saved"):
            st.success(f"All sets are also saved in the Downloads folder: `Downloads/{Path(result['saved']).name}` "
                       "(one folder per set).")
            if hasattr(os, "startfile") and st.button("📂 Open the folder", key="open_saved"):
                os.startfile(str(result["saved"]))  # Windows only; the browser is on this PC
        elif result.get("save_error"):
            st.warning("The Downloads folder could not be written. Use the download buttons instead.")
        if st.button("💾 Save all sets to a folder in Downloads again", key="save_again",
                     help="Writes a new dated folder with the same files; nothing is overwritten."):
            try:
                result["saved"] = save_package(papers, meta, downloads_dir())
                result["save_error"] = ""
            except OSError as exc:
                st.error(f"Could not save the files to the Downloads folder ({exc.__class__.__name__}). "
                         "Use the download buttons instead.")
            else:
                st.rerun()

    current_post = None
    for index, paper in enumerate(papers):
        if several and paper.post != current_post:
            current_post = paper.post
            st.markdown(f"##### {current_post}")
        with st.container(border=True):
            head_left, head_docx, head_key, head_sources = st.columns([3, 1, 1, 1])
            quotas = result["quotas"].get(paper.post if several else "", {})
            mix = ", ".join(
                f"{name} {sum(1 for q in paper.questions if q.difficulty == name)}" for name in quotas
            )
            head_left.markdown(
                f'<div class="qpm-set-title">{html.escape(paper.label)}</div>'
                f'<div class="qpm-muted">{len(paper.questions)} questions · {html.escape(mix)}</div>',
                unsafe_allow_html=True,
            )
            answered = sum(1 for q in paper.questions if q.answer)
            head_key.download_button(
                "⬇ Answer key (.docx)",
                data=result["keys"][index],
                file_name=answer_key_filename(paper, meta),
                mime=DOCX_MIME,
                key=f"key_{index}",
                width="stretch",
                disabled=answered == 0,
                on_click="ignore",
                help=(f"Answers for {answered} of {len(paper.questions)} questions." if answered else
                      "No answers are known for this set. Upload an answer key in step 1."),
            )
            head_sources.download_button(
                "⬇ Sources (.txt)",
                data=result["sources"][index],
                file_name=sources_filename(paper, meta),
                mime="text/plain",
                key=f"src_{index}",
                width="stretch",
                on_click="ignore",
                help="Which document and question number each question was taken from. Not part of the paper.",
            )
            head_docx.download_button(
                "⬇ Word (.docx)",
                data=result["docx"][index],
                file_name=paper_filename(paper, meta),
                mime=DOCX_MIME,
                key=f"dl_{index}",
                width="stretch",
                on_click="ignore",
            )
            with st.expander("Preview questions"):
                for number, question in enumerate(paper.questions, start=1):
                    st.markdown(f"**{number}.** {_md_escape(question.stem)} "
                                f"*({_md_escape(question.difficulty or 'unset')} · {_md_escape(question.source)}, "
                                f"question {question.source_no or '?'}"
                                f"{' · answer ' + question.answer if question.answer else ''})*")
                    for blob in question.images:
                        st.image(blob, width=260)
                    if question.table:
                        st.table(pd.DataFrame([list(row) for row in question.table]))
                    for item in question.items:
                        st.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;({item.label}) {_md_escape(item.text)}",
                                    unsafe_allow_html=True)
                        for blob in item.images:
                            st.image(blob, width=140)


# --------------------------------------------------------------------------- #
# Main                                                                        #
# --------------------------------------------------------------------------- #
def main() -> None:
    _render_sidebar()

    st.markdown(
        '<div class="qpm-hero"><h1>📝 Question Paper Maker</h1>'
        "<p>Combine question banks in blocks, audit the pool, and export disjoint, "
        "randomized Word papers with the chosen number of questions from each block.</p></div>",
        unsafe_allow_html=True,
    )

    report: Optional[ParseReport] = st.session_state.report
    active = _active_pool(report)
    has_pool = report is not None and bool(active)
    _render_stepper([
        "done" if report is not None else "active",                         # upload
        "done" if has_pool else ("active" if report is not None else "pending"),  # audit
        "active" if has_pool else "pending",                                 # configure
        "done" if st.session_state.papers else ("active" if has_pool else "pending"),  # export
    ])

    _step_upload()
    st.divider()
    _step_audit()

    report = st.session_state.report  # may have been refreshed by the upload step
    active = _active_pool(report)
    st.divider()
    config = _step_configure(active)
    st.divider()
    _step_export(config, active)


main()
