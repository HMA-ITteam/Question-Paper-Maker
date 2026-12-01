"""Question Paper Maker - Streamlit front end.

Run with::

    streamlit run app.py

Workflow:
    1. Upload question banks into three folders: Easy, Medium and Hard.
    2. Review the extracted, de-duplicated question pool and exclude any misparsed items.
    3. Configure the number of sets, questions per set, the difficulty split and the exam header.
    4. Generate disjoint, randomly ordered papers and download them as .docx or .zip.

Streamlit reruns this script on every interaction, so all expensive results
(parsed pool, generated papers, exported bytes) live in ``st.session_state``.
"""

from __future__ import annotations

import hashlib
import html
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
    sources_filename,
    zip_filename,
)
from generator import (
    GenerationError,
    check_split_capacity,
    generate_papers_by_difficulty,
    most_common_option_count,
    openings_error_message,
    option_problem,
    split_error_message,
)
from models import Paper, PaperMeta, ParseReport, Question
from parser import DIFFICULTY_LEVELS, parse_grouped
from readers import SUPPORTED_EXTENSIONS

# Default difficulty split, matching the sample paper's 25 questions per set.
DEFAULT_SPLIT = {"Easy": 10, "Medium": 10, "Hard": 5}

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
    "audit_version": 0,      # bumped to reset the audit table editor
    "papers": None,          # dict with generated papers and export bytes
}
for _key, _value in _STATE_DEFAULTS.items():
    st.session_state.setdefault(_key, _value)
st.session_state.setdefault("uploader_version", 0)


def _reset_all() -> None:
    """Clear every result and give the file uploaders fresh keys so their files are dropped.

    Runs as a button callback, i.e. before the script reruns, so widget state can be changed.
    """
    for key, value in _STATE_DEFAULTS.items():
        st.session_state[key] = value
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
            (difficulty, tuple((getattr(f, "file_id", None) or f.name, f.size) for f in files))
            for difficulty, files in groups
        ),
        tuple((target, f.name, f.size) for target, f in keys),
    )


def _excluded() -> Set[int]:
    return st.session_state.excluded or set()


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
    return {q.uid: problem for q in report.questions if (problem := option_problem(q, required))}


def _active_pool(report: Optional[ParseReport]) -> List[Question]:
    if report is None:
        return []
    excluded = _excluded()
    blocked = _option_problems(report)
    return [q for q in report.questions if q.uid not in excluded and q.uid not in blocked]


def _pools_by_difficulty(active: List[Question]) -> Dict[str, List[Question]]:
    pools: Dict[str, List[Question]] = {level: [] for level in DIFFICULTY_LEVELS}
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
            "1. **Upload** question banks into the **Easy**, **Medium** and **Hard** folders.\n"
            "   Optionally add an **answer key** for a question bank.\n"
            "2. **Audit** the pool, untick anything misparsed and choose 4 or 5 options per question.\n"
            "3. **Configure** sets, questions per set and how many come from each difficulty.\n"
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
                "- Duplicate and near-duplicate questions (≥ 92% similar), across all folders\n"
                "- Original numbering (papers are renumbered from 1)"
            )

        st.divider()
        st.button("Start over", width="stretch", help="Clear all uploads and results",
                  on_click=_reset_all)


# --------------------------------------------------------------------------- #
# Step 1 - Upload and parse                                                   #
# --------------------------------------------------------------------------- #
def _step_upload() -> None:
    st.markdown("#### 1 · Upload question banks by difficulty")
    st.caption("Put each question bank in the folder that matches its difficulty. "
               "Several files can go in one folder.")

    columns = st.columns(len(DIFFICULTY_LEVELS))
    groups = []
    for column, level in zip(columns, DIFFICULTY_LEVELS):
        with column:
            files = st.file_uploader(
                f"📁 {level}",
                type=[ext.lstrip(".") for ext in SUPPORTED_EXTENSIONS],
                accept_multiple_files=True,
                key=f"upl_{level}_{st.session_state.uploader_version}",
            )
        groups.append((level, files or []))

    all_files = [f for _, files in groups for f in files]
    if not all_files:
        st.info("Upload at least one question bank to begin.")
        return

    # Every folder can hold several files, so each file gets a unique label ("Easy: name.docx").
    named_groups = [(level, list(zip(_unique_names(files), files))) for level, files in groups]
    bank_labels = [f"{level}: {name}" for level, pairs in named_groups for name, _ in pairs]

    # Answer keys: one per question bank, each assigned to the bank it belongs to.
    key_pairs = []
    with st.expander("🔑 Answer keys (one for every question file)", expanded=True):
        st.caption("Upload the answer key of every question file, in any folder. Each key is matched to its "
                   "file by name (you can change the choice), and each answer goes to the question with the "
                   "same number in that file. Keys can be lines like `1. B` or `1-B 2-C`, or a table of "
                   "question number and answer; headings are ignored. Answers printed inside a bank "
                   "(`Correct Option - 2`) are read automatically.")
        key_files = st.file_uploader(
            "Answer key file(s)",
            type=["txt", "csv", "xlsx", "docx", "pdf"],
            accept_multiple_files=True,
            key=f"upl_keys_{st.session_state.uploader_version}",
        )
        key_files = list(key_files or [])
        guesses = guess_key_targets([f.name for f in key_files], bank_labels)
        banks_id = hashlib.md5("|".join(bank_labels).encode("utf8")).hexdigest()[:8]  # new guesses when banks change
        for index, key_file in enumerate(key_files):
            target = st.selectbox(
                f"🔑 {key_file.name} is the answer key of",
                bank_labels,
                index=guesses[index],
                key=f"key_target_{st.session_state.uploader_version}_{banks_id}_{index}_{key_file.name}",
            )
            key_pairs.append((target, key_file))

        # One row per question file: which key it will get.
        by_bank: Dict[str, List[str]] = {}
        for target, key_file in key_pairs:
            by_bank.setdefault(target, []).append(key_file.name)
        overview = pd.DataFrame(
            [
                {"Folder": label.split(": ", 1)[0], "Question file": label.split(": ", 1)[1],
                 "Answer key": ", ".join(by_bank.get(label, [])) or "— none yet —"}
                for label in bank_labels
            ]
        )
        st.dataframe(overview, hide_index=True, width="stretch")
    st.session_state.has_keys = bool(key_pairs)
    doubled = {label: names for label, names in by_bank.items() if len(names) > 1}
    unkeyed = [label for label in bank_labels if label not in by_bank]
    if doubled:
        st.error("Two keys are assigned to the same question file: "
                 + "; ".join(f"`{label}` ← {', '.join(names)}" for label, names in doubled.items())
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

    counts = ", ".join(f"{level}: {len(files)}" for level, files in groups)
    total_kb = sum(f.size for f in all_files) / 1024
    st.caption(f"{len(all_files)} file(s) selected ({counts}) · {total_kb:,.1f} KB")

    if any(f.size == 0 for f in all_files):
        st.warning("One or more selected files are empty and will be reported as errors.")

    if stale:
        st.warning("The uploaded files have changed since the last extraction. Extract again to refresh the pool.")

    if st.button("Extract questions", type="primary", disabled=bool(doubled)):
        prepared = [
            (level, [(name, f.getvalue()) for name, f in pairs]) for level, pairs in named_groups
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
        st.session_state.cfg_options = f"{most_common_option_count(report.questions)} options"
        st.session_state.upload_sig = signature
        st.session_state.excluded = set()
        st.session_state.audit_version += 1
        st.session_state.papers = None
        st.rerun()


# --------------------------------------------------------------------------- #
# Step 2 - Audit                                                              #
# --------------------------------------------------------------------------- #
def _type_label(kind: str) -> str:
    return {"mcq": "MCQ", "subparts": "Sub-parts"}.get(kind, "Descriptive")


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
                "Difficulty": q.difficulty or "-",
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
        disabled=["ID", "Difficulty", "Source", "No.", "Type", "Options", "Answer", "Question", "Flags"],
        column_config={
            "Include": st.column_config.CheckboxColumn("Include", width="small"),
            "ID": st.column_config.NumberColumn("ID", width="small"),
            "Difficulty": st.column_config.TextColumn("Difficulty", width="small"),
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

    active = _active_pool(report)
    pools = _pools_by_difficulty(active)
    with metrics_slot:
        m1, m2, m3, m4, m5, m6 = st.columns(6)
        m1.metric("Pool Size", len(active), help="Unique questions currently included")
        m2.metric("Easy", len(pools["Easy"]))
        m3.metric("Medium", len(pools["Medium"]))
        m4.metric("Hard", len(pools["Hard"]))
        m5.metric("Duplicates removed", report.duplicates_removed,
                  help="Repeats found across all folders and within them")
        m6.metric("Answers known", sum(1 for q in active if q.answer),
                  help="Questions in the pool that have an answer, from an answer key or from the bank itself")


# --------------------------------------------------------------------------- #
# Step 3 - Configure                                                          #
# --------------------------------------------------------------------------- #
def _step_configure(active: List[Question]) -> Optional[Dict]:
    st.markdown("#### 3 · Configure papers")
    if not active:
        st.caption("Include at least one question in the audit step to configure papers.")
        return None

    left, right = st.columns([1, 1])
    with left:
        sets = int(st.number_input("Number of sets", min_value=1, max_value=500, value=4, step=1,
                                   key="cfg_sets"))
        per_set = int(st.number_input("Questions per set", min_value=1, max_value=2000, value=25,
                                      step=1, key="cfg_per_set"))
        label_style = st.radio("Set identifiers", ["Set A, B, C…", "Set 1, 2, 3…"], horizontal=True,
                               key="cfg_labels")

        st.markdown("**Questions per set from each difficulty**")
        split_cols = st.columns(len(DIFFICULTY_LEVELS))
        quotas: Dict[str, int] = {}
        for column, level in zip(split_cols, DIFFICULTY_LEVELS):
            with column:
                quotas[level] = int(st.number_input(
                    level, min_value=0, max_value=2000, value=DEFAULT_SPLIT[level], step=1,
                    key=f"cfg_split_{level}",
                ))
    with right:
        with st.expander("Exam header (optional)", expanded=True):
            meta = PaperMeta(
                institution=st.text_input("Institution", value="HLL MANAGEMENT ACADEMY", key="meta_inst"),
                exam_name=st.text_input("Exam / test name", key="meta_exam"),
                subject_code=st.text_input("Subject code", key="meta_code"),
                exam_date=st.text_input("Date", key="meta_date", placeholder="e.g. 15 March 2027"),
                duration=st.text_input("Duration", value="30 Minutes", key="meta_duration",
                                       placeholder="e.g. 3 Hours"),
                max_marks=st.text_input("Maximum marks", key="meta_marks", placeholder="e.g. 100"),
            )

    allow_repeats = st.checkbox(
        "Allow questions to repeat across sets when the pool is small",
        key="cfg_repeats",
        help="Every set is still shuffled, never contains the same question twice, and no two sets start "
             "with the same question. Questions are only reused as much as the pool size forces.",
    )
    pools = _pools_by_difficulty(active)
    capacities = check_split_capacity(pools, quotas, sets, allow_repeats)
    required_total = sets * sum(quotas.values())
    m1, m2, m3 = st.columns(3)
    m1.metric("Pool Size", len(active))
    m2.metric("Sets Requested", sets, help=f"{sets} sets × {sum(quotas.values())} questions = {required_total} needed")
    if allow_repeats:
        m3.metric("Reused question slots", sum(c.repeated for c in capacities),
                  help="Places in the sets that are filled by a question that another set also has")
    else:
        m3.metric("Utilization", f"{100.0 * required_total / len(active):.1f}%",
                  help="Share of the unique pool this request uses (over 100% is not possible)")

    feasible = True
    split_total = sum(quotas.values())
    if split_total != per_set:
        feasible = False
        st.error(
            f"⛔ The difficulty split adds up to {split_total}, but there are {per_set} questions per set. "
            f"Make the Easy, Medium and Hard numbers add up to {per_set}."
        )
    if split_total < 1:
        feasible = False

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

    message = split_error_message(capacities)
    if not message and allow_repeats and split_total >= 1:
        message = openings_error_message(pools, quotas, sets)
    if message:
        feasible = False
        st.error(f"⛔ Generation blocked. {message}")
    elif allow_repeats:
        rows = [
            {"Difficulty": c.difficulty, "Available": c.available,
             "Per set": c.per_set, "Reused slots": c.repeated}
            for c in capacities
        ]
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
    else:
        rows = [
            {"Difficulty": c.difficulty, "Available": c.available,
             "Needed": c.required, "Left over": c.available - c.required}
            for c in capacities
        ]
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")

    style = "letters" if label_style.startswith("Set A") else "numbers"
    return {
        "sets": sets,
        "per_set": per_set,
        "quotas": quotas,
        "label_style": style,
        "meta": meta,
        "allow_repeats": allow_repeats,
        "feasible": feasible,
    }


# --------------------------------------------------------------------------- #
# Step 4 - Generate and export                                                #
# --------------------------------------------------------------------------- #
def _config_key(config: Dict, active: List[Question]) -> tuple:
    meta: PaperMeta = config["meta"]
    return (
        config["sets"],
        config["per_set"],
        tuple(sorted(config["quotas"].items())),
        config["label_style"],
        config["allow_repeats"],
        tuple(sorted(vars(meta).items())),
        tuple(q.uid for q in active),
    )


def _generate(config: Dict, active: List[Question]) -> None:
    try:
        with st.spinner("Generating randomized, disjoint papers…"):
            papers = generate_papers_by_difficulty(
                _pools_by_difficulty(active),
                config["quotas"],
                config["sets"],
                config["label_style"],
                allow_repeats=config["allow_repeats"],
            )
            meta: PaperMeta = config["meta"]
            docx_files = {p.label: build_paper_docx(p, meta) for p in papers}
            source_files = {p.label: build_sources_txt(p, meta) for p in papers}
            key_files = {p.label: build_answer_key_docx(p, meta) for p in papers}
            zip_bytes = build_zip(papers, meta)
    except GenerationError as exc:
        st.error(f"⛔ {exc}")
        return
    except Exception as exc:
        st.error(f"Export failed: {exc.__class__.__name__}: {exc}")
        return

    st.session_state.papers = {
        "papers": papers,
        "meta": meta,
        "docx": docx_files,
        "sources": source_files,
        "keys": key_files,
        "zip": zip_bytes,
        "key": _config_key(config, active),
    }


def _step_export(config: Optional[Dict], active: List[Question]) -> None:
    st.markdown("#### 4 · Generate and export")
    if config is None:
        return

    generate_disabled = not config["feasible"] or not active
    if st.button("Generate question papers", type="primary", disabled=generate_disabled):
        _generate(config, active)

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
    first_questions = len({paper.questions[0].uid for paper in papers})
    st.markdown(
        ('<span class="qpm-badge">✓ Disjoint sets</span>' if not reused else
         f'<span class="qpm-badge">↻ {reused} question(s) used in more than one set</span>')
        + (f'<span class="qpm-badge">✓ {first_questions} different opening questions</span>')
        + '<span class="qpm-badge">✓ Difficulty split met</span>',
        unsafe_allow_html=True,
    )
    st.download_button(
        "⬇ Download all sets (.zip)",
        data=result["zip"],
        file_name=zip_filename(meta),
        mime="application/zip",
        type="primary",
    )

    for paper in papers:
        with st.container(border=True):
            head_left, head_docx, head_key, head_sources = st.columns([3, 1, 1, 1])
            mix = ", ".join(
                f"{level} {sum(1 for q in paper.questions if q.difficulty == level)}"
                for level in DIFFICULTY_LEVELS
            )
            head_left.markdown(
                f'<div class="qpm-set-title">{html.escape(paper.label)}</div>'
                f'<div class="qpm-muted">{len(paper.questions)} questions · {html.escape(mix)}</div>',
                unsafe_allow_html=True,
            )
            answered = sum(1 for q in paper.questions if q.answer)
            head_key.download_button(
                "⬇ Answer key (.docx)",
                data=result["keys"][paper.label],
                file_name=answer_key_filename(paper, meta),
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"key_{paper.label}",
                width="stretch",
                disabled=answered == 0,
                help=(f"Answers for {answered} of {len(paper.questions)} questions." if answered else
                      "No answers are known for this set. Upload an answer key in step 1."),
            )
            head_sources.download_button(
                "⬇ Sources (.txt)",
                data=result["sources"][paper.label],
                file_name=sources_filename(paper, meta),
                mime="text/plain",
                key=f"src_{paper.label}",
                width="stretch",
                help="Which document and question number each question was taken from. Not part of the paper.",
            )
            head_docx.download_button(
                "⬇ Word (.docx)",
                data=result["docx"][paper.label],
                file_name=paper_filename(paper, meta),
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"dl_{paper.label}",
                width="stretch",
            )
            with st.expander("Preview questions"):
                for number, question in enumerate(paper.questions, start=1):
                    st.markdown(f"**{number}.** {_md_escape(question.stem)} "
                                f"*({question.difficulty or 'unset'} · {_md_escape(question.source)}, "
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
        "<p>Merge Easy, Medium and Hard question banks, audit the pool, and export disjoint, "
        "randomized Word papers with the chosen difficulty mix.</p></div>",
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
