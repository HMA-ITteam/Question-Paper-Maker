# CLAUDE.md: Question Paper Maker

Project notes for future sessions. Read this before changing code.

## What the app does

A Streamlit app that builds disjoint, randomised question papers (sets) from question banks and exports each set as a Word file in the layout of a blank question-paper template.

Workflow in `app.py`:

1. **Upload** question banks into three boxes: **Easy**, **Medium**, **Hard** (one per folder). Accepted: `.docx .pdf .txt .csv .xlsx`. Optionally upload **answer keys**, each tied (selectbox, auto-guessed from the file name) to one bank.
2. **Audit**: review the extracted pool, untick misparsed items, see per-difficulty counts. Choose the **mandatory option count** (4 or 5, or don't enforce): questions that do not have exactly that many options are left out of the pool (reason shown).
3. **Configure**: number of sets, questions per set, a difficulty split (Easy/Medium/Hard counts per set, which must add up to questions per set), labels, the exam header, and a checkbox to **allow questions to repeat across sets** when the pool is small.
4. **Export**: generate, preview, download each set as `.docx`, an `_AnswerKey.docx` (table) and a `_Sources.txt` (which document and question number every question came from), or everything as a `.zip`.

## Run and test

```
.\.venv\Scripts\activate          # PowerShell; plain `activate` fails, the `.\` prefix is needed
pip install -r requirements.txt
streamlit run app.py
python -m pytest tests -q         # or: python -m unittest discover -s tests -v
```

Python 3.10+. Pinned: streamlit 1.58.0, python-docx 1.2.0, pdfplumber 0.11.9, pandas 2.3.3, openpyxl 3.1.5, rapidfuzz 3.13.0. Last full run: 66 tests passing, pyflakes clean. Pictures use Pillow (already installed with streamlit); no new pins.

## Layout

| File | Responsibility |
|---|---|
| `app.py` | Streamlit UI only. Session state, the four steps. No parsing logic. |
| `models.py` | Dataclasses: `Line`, `QuestionItem`, `Question` (has `difficulty`), `Paper`, `PaperMeta`, `ParseReport`, `SourceStats`. |
| `readers.py` | Turns each file into `Line`s (keeps page, Word list level and Word list id, table groups). Raises `ReadError` with user-facing messages. |
| `parser.py` | Noise removal, segmentation into questions and options, cleanup, de-duplication. `parse_grouped()` takes the difficulty folders; `parse_sources()` is a wrapper. |
| `generator.py` | Capacity checks, disjoint sampling, invariant checks. `generate_papers()` (no split) and `generate_papers_by_difficulty()` (with split). |
| `exporter.py` | Fills `QNS.docx` for each set (pagination, pictures, tables, RTL), writes the zip. `_build_generic_docx` is a fallback used only if the template is missing. |
| `sources.py` | Builds the per-set source report and the per-set answer key text. Never part of the paper. |
| `answerkey.py` | Reads an uploaded answer key (`1. B`, `1-B 2-C`, tables, bare lists) and attaches answers to questions by `source_no`; guesses which bank a key belongs to. |
| `QNS.docx` | **The question-paper template** (blank: header table, instructions box, BLANK PAGE, empty question area, ROUGH WORK page). Do not change its structure without asking. |
| `tests/test_pipeline.py` | All tests. `tests/fixtures/sample_paper_filled.docx` is a filled sample; `images_table_hindi.pdf` is a PDF with a picture, a ruled match table and Hindi text. |
| `output/` | Generated sets (`Set_A_Question_Paper.docx` ...). Regenerated on request. |
| `snapshots/` | Timestamped copies of the project state, with a manifest. |

## Rules the code depends on

**Parsing (parser.py)**
- Questions are recognised by: `Que. N` / `Question N` / `Q N` (explicit), bare `N.` / `N)`, Word list items (the list whose items end in `?` is the question list; items of other lists are options), and top-level list items.
- A bare number is an option when it is the next option number for the current question. Once a question has an option, the next number in sequence is an option. A bare `1.` restarting after 5+ numbered lines is treated as the start of a new options block, and the earlier list is folded into the stem.
- `Que. N` is always a new question. Under explicit numbering, bare numbers are options.
- Roman-numeral lines (`I.`, `II.`) are statement text, kept in the stem, not options.
- Noise: page numbers, repeated page headers (only counted for lines with at least 4 letters, so option lines like `1. 12` are never headers), headings, instructions, `N Questions`, ALL-CAPS section titles (never applied to list items or numbered lines).
- Blank numbered options are kept as `[image option: insert manually]`, unless a picture was found for them.
- **Pictures**: DOCX pictures (PNG/JPEG/GIF/BMP/TIFF, in paragraphs and table cells) and PDF pictures (rendered from the page; logos repeated on 3+ pages and tiny icons are skipped) stay with the line they were on: stem picture, or option picture. EMF/WMF and vector drawings are not extracted. PDF pictures are flagged `picture taken from the PDF: check its position`.
- **Tables inside a question** ("match the following"): a DOCX table, or a ruled PDF table, that is not a question-bank table and does not look like a candidate/instruction box is kept whole as `Question.table` and written as a bordered table. Borderless PDF tables stay plain text.
- **Other languages**: text is Unicode throughout. Uncased scripts (Hindi, Tamil, Arabic, Chinese) are never dropped as "ALL-CAPS headings"; option labels in other scripts such as (क) (ख) work; stems ending `?`, `।`, `؟` are recognised. PDFs with broken font encoding can still give garbled text (an extraction problem, not fixable here).
- **Source numbers**: every question keeps `source_no` (the number printed in the document; a table `Sr. No.` cell; otherwise its position in the file).
- **Separator and stamp noise**: lines such as `==========SET-3 ============Submitted on 04.11.2024==========`, rows of `=`/`-`/`_`, bare dates, `Submitted/Downloaded/Printed on ...`, URLs are dropped. Decoration inside a question or option line is cut out (`_clean_text`). Underscore blanks in fill-in-the-blank questions are kept (only runs of 10+ `_` or whole-line separators go).
- **Answers in the bank**: `Correct Option - 2` / `Answer: B` under a question is stored as `Question.answer` (letter). These lines are exempt from the repeated-header filter. An uploaded key replaces them. The answer is also copied onto the kept copy of a removed duplicate.
- **Numbering notes**: each file is checked for missing or repeated question numbers (`SourceStats.notes`, shown in the per-file summary).
- **Options**: 4 or 5 (up to 6) options are recognised in every layout, including inline `(a) .. (e)`. Flag `N options (expected 4 or 5)` otherwise.
- **Numbers are content**: a bare number line (`22`, `120`, `1872`, `6.5`, `5`) is an option, never a page number or marks, unless it is a PDF page number: first/last lines of a PDF page whose value equals the page number (or follows a steady offset on 2+ pages). `[5]` / `5 marks` stay marks noise. `Page 3`, `3 of 9`, `- 3 -` are always page noise. TXT page numbers need form feeds.
- **Running headers/footers** (text repeated on 3+ PDF pages) are removed only in the first/last 3 lines of a page and never if the line has a question/option label. A common option such as `(d) None of the above` repeated on many pages must survive.
- **Options on the next page**: noise between a stem and its options (header, page number, `==SET==` banners) is removed, so the options rejoin their question. Unlabelled option blocks (4-5 short plain lines after a stem) become options (`_split_unlabelled_options`); wrapped stem lines before the block stay in the stem. `(a)..(d)` options make an MCQ even if the stem has no `?`, when the bodies are short and do not end in `?`/`.`. One-word all-caps lines (`FDA`, `PTC`) are options, not headings. `(a)` options never take a bare `5.` as another option, and `5. <long sentence>` after four numbered options is question 5.
- **Word numbering from styles**: a paragraph whose numbering comes from its style (not `w:numPr` on the paragraph) is still a list item. The question list is the list with the shortest runs (questions are separated by their options), not the most used one.
- **Source numbers** count only questions that survive, continuing from the last printed number.
- Layout tables in DOCX (no question column header) are skipped.
- De-duplication: exact (stem and options) and near-duplicate (stem similarity >= 92 and the same numbers, and options also similar). Shared stems with different options are kept.
- Duplicates across difficulty folders: the copy from the first folder listed (Easy, Medium, Hard) is kept; the removed copies are recorded in `Question.also_in` and shown in the source report.
- Pictures and tables count as content in de-duplication (same words over a different figure are kept). The same options in a different order are the same question.

**Generation (generator.py)**
- Sets are disjoint by construction and re-checked (`verify_disjoint`, `verify_unique_openings`).
- The set name (`Set A`) exists only in the UI and file names, never inside the paper.
- **Repeats (optional, `allow_repeats`)**: a difficulty whose pool is smaller than quota x sets is dealt like a deck (reshuffled when it runs out; a set never gets a question twice); difficulties with enough questions stay disjoint. Every set is shuffled, and no two sets start with the same question (bipartite matching, `_assign_distinct_openings`). Errors: a set needs `quota` different questions per difficulty, and sets need at least as many different questions as sets.
- **Mandatory option count** is enforced in `app.py` (`_active_pool`) through `generator.option_problem`: only MCQ with exactly 4 (or 5) options enter the pool. The template instruction text switches to `(a), (b), (c), (d) and (e)` when a paper has 5 options.
- **Answer keys are required**: the upload step lists banks without a key; after extraction each file shows `Answers known x of y`; generation is blocked while an included question has no answer, unless the user ticks `Generate even though some answers are missing` (key shows `?`). Banks that print their own answers need no key. A key `.docx` may hold its table as an embedded Word/Excel object (a picture in the page); `word/embeddings/*.docx|xlsx` is read too. Headings in a key are ignored (only number-answer pairs are read).
- **Many files per folder, one key each**: files get unique labels (`Easy: name.docx`, repeats become `name (2).docx`). Keys are guessed one-to-one (`guess_key_targets`: name similarity plus level words low/easy, moderate/standard/medium, high/hard) and shown in an overview table (folder, question file, key); two keys on one file block Extract. After extraction `ParseReport.key_checks` verifies every key (answers in key, questions in file, matched, leftovers) and names a better-fitting file when counts show a swap. Same-sized files cannot be cross-checked from content, so the step 1 table is the safeguard.
- **Answer key per set**: `<file>_AnswerKey.docx` (Word, Arial 12): exam name, `Answer Key`, the set label, then a bordered table `Question No. | Option` (`a`..`e`, `?` when unknown) in paper order. It can be uploaded again as a key. Included in the zip when at least one answer is known. `build_answer_key_txt` (plain text) still exists but the UI and zip use the Word file.
- Randomness: `random.SystemRandom`. Tests pass `random.Random(seed)`.
- Difficulty split: each difficulty is sampled from its own pool. The split is the same for every set.
- Capacity errors name each short folder and the exact shortfall.

**Export (exporter.py)**
- The template is `QNS.docx`. Fill points: institution (`HLL MANAGEMENT ACADEMY`), title blank `_______` (replaced by exam name), header cells (date, duration, max marks; default max marks = questions x 2), instruction text `(25 nos)`, the question area between BLANK PAGE and ROUGH WORK. The footer is the template's own page numbers.
- Questions: decimal list (`1.`), Arial **12** pt, left-aligned. Options: lower-letter list (`a.` to `d.`), restarting at `a.` for every question (a new numbering instance per question), Arial 12 pt, left-aligned.
- Spacing: 8 pt gap under the question before its options; options at **1.5 line spacing** (options holding a picture use single spacing); 14 pt after the last option. The template's List Paragraph `contextualSpacing` is removed so the gaps show.
- Pagination: at most **5 questions per page** (`pageBreakBefore` on the first question of each page). A height estimate (`_paginate`) starts a page early when five would not fit (long stems, pictures, tables). Word does the real layout, so the estimate is a guard, not a guarantee.
- **ROUGH WORK is last and on an even page**: the question pages end with a section break and the final section is `evenPage`; Word inserts a blank page when needed.
- **No set name in the paper**: no `SET A` line under the title, none in the footer (the template's own `Page N of M` stays), none in the document title. Files are still named `<exam>_Set_A.docx`.
- Right-to-left text (Arabic, Urdu, Hebrew) gets `w:bidi` / `w:rtl`.
- Source report: `<file>_Sources.txt` per set (UTF-8 with BOM): part 1 by document (question numbers taken and where they appear in the paper), part 2 in paper order, with removed duplicates.

## Deployment

`DEPLOY.md` has the Streamlit Community Cloud steps (GitHub repo, `app.py`, Python 3.12). `.gitignore` keeps `.venv`, `output/`, `snapshots/` and the user's sample key out of the repo; `QNS.docx` must be committed. There is no git repo in the project yet and nothing has been deployed; the user has to push and click Deploy (no GitHub login on this PC).

## Reference files

The user's real Pharmacist banks and keys are on the Desktop: `pharmacist (Low level)`, `(standard level)`, `(high level)` (each a `... qp.docx` plus an answer key `.docx`; the high-level key is an embedded object). Useful for regression checks: 20 questions x 4 options each, numeric options such as `22`, `1872`, `6.5`.

## Decisions the user has made

- Output format is the sample paper (`QNS.docx`), not a generic layout.
- Fonts: Arial 12 pt, questions and options; left-aligned. (Was 11 pt until the user asked for 12.)
- Layout asks from the user: no set name in the paper; a gap between a question and its options; options spaced at 1.5 (read as line spacing: confirm if they meant indentation); max 5 questions per page; ROUGH WORK last on an even page; source info goes in a separate text file, not in the paper.
- Default configuration: 4 sets, 25 questions per set, split Easy 10 / Medium 10 / Hard 5, institution `HLL MANAGEMENT ACADEMY`, duration `30 Minutes`.
- Papers must not repeat questions across sets. Within a difficulty, questions are randomised.
- Small pools: the user wants sets to be possible even when the pool is limited (shuffle and reuse), as long as no two sets start with the same question. Strict no-repeat stays the default; the checkbox turns reuse on.
- Every question must have the same number of options (4 or 5 per exam).
- The user works on Windows with PowerShell. Their question banks are in `C:\Users\Netcom\Downloads\` (sub-folders `easy`, `medium`, `hard`).

## Known limitations and open items

- **Downloads folder problem (open):** `hard\1727460394.pdf` and `medium\1727460394.pdf` are the same file, so Hard contributes 0 questions after de-duplication. The user has to put real Hard questions in `hard\`.
- Raster pictures are extracted and embedded; vector drawings, EMF/WMF and pictures inside XLSX/CSV are not. Questions that refer to a figure with none found are flagged (`refers to a figure or table`). Math written as images in PDFs may land under the stem as separate pictures.
- A question with no text (for example `Que. 32` whose stem is an image) is flagged.
- Scanned PDFs (no text layer) are rejected. Legacy `.doc` is rejected. Password-protected PDFs are rejected.
- PDF tables come out as plain text lines inside the question stem.
- Answer keys are matched by question number only. If a bank's numbering is wrong (merged or dropped questions) answers can shift: check the numbering notes in the audit. Keys that restart numbering per set are not supported (first answer wins, repeats are reported).
- The title keeps the `_______` blank unless an exam name is entered in the app.
- The date cell of the template holds `&`, which is left unless a date is entered.
- No visual check in real Word has been done (LibreOffice is not installed; PyMuPDF can open .docx but ignores numbering, fonts and page breaks, so it is not a valid preview). Layout checks are structural only, through python-docx.

## Working notes for Claude

- Keep `app.py` free of parsing or generation logic. Put it in the modules.
- Before editing a file, read it. The user and tools sometimes change files on disk.
- When writing test or patch scripts, avoid nested escapes in shell heredocs (`\n` inside a quoted Python string turned into real line breaks twice). Write the file with the Write tool, then run it.
- Run `python -m pyflakes` and the tests after any change.
- Do not commit to git (there is no repo). Do not delete the user's files in Downloads.
- The scratch environment (`venv`, helper scripts, dumps) lives in the session scratchpad, not in the project.
