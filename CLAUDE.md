# CLAUDE.md: Question Paper Maker

Project notes for future sessions. Read this before changing code.

## What the app does

A Streamlit app that builds disjoint, randomised question papers (sets) from question banks and exports each set as a Word file in the layout of a blank question-paper template.

Workflow in `app.py`:

1. **Upload** question banks in **blocks** (changed 2026-12-03; it used to be fixed Easy/Medium/Hard folders). A block has a name (default `Block N`), one or more question documents and its answer key(s); `Add block` / `Remove` add or drop blocks (start: one block). Accepted: `.docx .pdf .txt .csv .xlsx`. A key is tied to one file of its block (automatic when the block has one file; otherwise a selectbox, guessed from the file name). Block names are made safe (`:` becomes `-`) and unique, and empty blocks are ignored.
2. **Audit**: review the extracted pool, untick misparsed items, see per-block counts. A **Removed duplicates** table shows each left-out copy beside the question it duplicates, with a Keep tick. Choose the **mandatory option count** (4 or 5, or don't enforce): questions that do not have exactly that many options are left out of the pool (reason shown).
3. **Configure**: number of sets, questions per set, **posts** (added 2026-12-03; `Add post` / `Remove`, start with one): each post has a name, its number of sets, questions per set, the questions taken from each block (default: an even split; must add up to questions per set) and an optional title for the paper. Posts are made from the same pool one after the other: a post takes questions no earlier post used; when a block has too few unused ones it is topped up at random with questions earlier posts used (never twice in one paper; `Paper.shared_with` and the sources file name the earlier post; the audit table shows `Reused from earlier posts`). Only a block smaller than one set blocks a post. Papers also try not to open with the same question as a paper of an earlier post, labels, the exam header, a checkbox **Shuffle the order of the questions inside every paper** (default on; with in-order selection the questions are still taken in order, then every paper is shuffled and no two start alike) and a checkbox **Take questions in order** (default on: Set A gets the first questions, Set B the next, random once the pool ends) and a checkbox to **allow questions to repeat across sets** when the pool is small.
4. **Export**: generate, preview, download each set as `.docx`, an `_AnswerKey.docx` (table) and a `_Sources.txt` (which document and question number every question came from), or everything as a `.zip` (one folder per set with its paper, answer key and sources file). Every generation also **saves the same folders to Downloads** (`<home>/Downloads/<exam>_All_Sets_<date>_<time>`, tick box on by default, buttons *Open the folder* and *Save again*), because the user's browser blocks `.zip` downloads.

## Run and test

```
.\.venv\Scripts\activate          # PowerShell; plain `activate` fails, the `.\` prefix is needed
pip install -r requirements.txt
streamlit run app.py
python -m pytest tests -q         # or: python -m unittest discover -s tests -v
```

Python 3.10+. Pinned: streamlit 1.58.0, python-docx 1.2.0, pdfplumber 0.11.9, pandas 2.3.3, openpyxl 3.1.5, rapidfuzz 3.13.0. Last full run: 85 tests passing (`python -m unittest discover -s tests`; pytest and pyflakes are not installed in `.venv`). Pictures use Pillow (already installed with streamlit); no new pins.

## Layout

| File | Responsibility |
|---|---|
| `app.py` | Streamlit UI only. Session state, the four steps. No parsing logic. |
| `models.py` | Dataclasses: `Line`, `QuestionItem`, `Question` (its `difficulty` field now holds the **block name**; the name was kept to limit churn), `Paper`, `PaperMeta`, `ParseReport`, `SourceStats`. |
| `readers.py` | Turns each file into `Line`s (keeps page, Word list level and Word list id, table groups). Raises `ReadError` with user-facing messages. |
| `parser.py` | Noise removal, segmentation into questions and options, cleanup, de-duplication. `parse_grouped()` takes the blocks as `(block name, files)`; `parse_sources()` is a wrapper. |
| `generator.py` | Capacity checks, disjoint sampling, invariant checks. `generate_papers()` (no split), `generate_papers_by_difficulty()` (per-block counts; `sequential` deals in three phases, `blockwise` / `shuffle_order` choose how loose sets are arranged) and `generate_posts()` / `check_posts()` (`PostPlan`: several posts from one pool). `Paper` has `post` and an optional own `meta`. |
| `exporter.py` | Fills `QNS.docx` for each set (pagination, pictures, tables, RTL), writes the zip (`package_files` lists every file once; `build_zip` zips it, `save_package` writes it as folders, `downloads_dir` finds the real Downloads folder). `_build_generic_docx` is a fallback used only if the template is missing. |
| `sources.py` | Builds the per-set source report and the per-set answer key text. Never part of the paper. |
| `answerkey.py` | Reads an uploaded answer key (`1. B`, `1-B 2-C`, tables, bare lists) and attaches answers to questions by `source_no`; guesses which bank a key belongs to. |
| `QNS.docx` | **The question-paper template** (blank: header table, instructions box, BLANK PAGE, empty question area, ROUGH WORK page). Do not change its structure without asking. |
| `tests/test_pipeline.py` | All tests. `tests/fixtures/sample_paper_filled.docx` is a filled sample; `images_table_hindi.pdf` is a PDF with a picture, a ruled match table and Hindi text. |
| `output/` | Old generated sets (`Set_A_Question_Paper.docx` ...); new runs are saved to Downloads instead. |
| `snapshots/` | Timestamped copies of the project state, with a manifest. |

**Zip download problem (2026-12-03, open):** the user's browser/organisation shows "Couldn't download - Something went wrong. ... contact your organization" for the `.zip` (hash-like file name) while single `.docx`/`.txt` downloads work, so `.zip` is probably blocked outside the app. Download buttons use `on_click="ignore"`; as a workaround every generation also **saves everything to `<home>/Downloads/<exam>_All_Sets_<date>_<time>`** (checkbox `Save ... to a folder in Downloads`, default on; `exporter.downloads_dir` finds the real Downloads folder (changed 2026-12-07: no `Desktop\Question Papers` any more; on another PC the Desktop path was `/home/appuser/Desktop`, unreachable for the visitor). **A server can never write to a visitor's own Downloads folder**: the server-side folder is offered only when the browser is on the same PC (`_is_local_session`: `Host` header is localhost/127.0.0.1); every other session just gets the browser download buttons (`.zip`, per-set `.docx`, key, sources), which land in the visitor's own Downloads folder on any OS, `save_package` writes the zip layout; buttons to open the folder and to save again). Generation also guarantees the exact number of sets and that no two papers of a post have the same question order (`_make_papers_differ`). Paper order option: shuffle all, shuffle block by block (`blockwise`), or none (`shuffle_order`/`blockwise` in `generate_papers_by_difficulty`).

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
- **Unlabelled Word-list options** (changed 2026-12-07): options that are Word list sub-items have no printed label (`''`). They count as an MCQ when there are 2-6 of them and the stem is not an orphan `...:` intro (a stem ending `:` needs 4 or 5). Before this, questions whose stem had no `?` became `subparts` and the option-count check dropped them (47 of 100 in `HLL 100 QP.docx`). See `unlabelled_mcq` in `finalize()`.
- **Merged options** (`_split_merged_options`, 2026-12-07): a question with 2-3 options where one option holds the next option's typed label (`1947 d.1945`) is split there, only if the result is exactly 4 or 5 options and the embedded letter is the next in sequence; no pictures. Flagged `two options were typed on one line and were split: check them`. Not handled: merged options without a letter, merged options in a question that already has 4.
- **Numbers are content**: a bare number line (`22`, `120`, `1872`, `6.5`, `5`) is an option, never a page number or marks, unless it is a PDF page number: first/last lines of a PDF page whose value equals the page number (or follows a steady offset on 2+ pages). `[5]` / `5 marks` stay marks noise. `Page 3`, `3 of 9`, `- 3 -` are always page noise. TXT page numbers need form feeds.
- **Running headers/footers** (text repeated on 3+ PDF pages) are removed only in the first/last 3 lines of a page and never if the line has a question/option label. A common option such as `(d) None of the above` repeated on many pages must survive.
- **Options on the next page**: noise between a stem and its options (header, page number, `==SET==` banners) is removed, so the options rejoin their question. Unlabelled option blocks (4-5 short plain lines after a stem) become options (`_split_unlabelled_options`); wrapped stem lines before the block stay in the stem. `(a)..(d)` options make an MCQ even if the stem has no `?`, when the bodies are short and do not end in `?`/`.`. One-word all-caps lines (`FDA`, `PTC`) are options, not headings. `(a)` options never take a bare `5.` as another option, and `5. <long sentence>` after four numbered options is question 5.
- **Word numbering from styles**: a paragraph whose numbering comes from its style (not `w:numPr` on the paragraph) is still a list item. The question list is the list with the shortest runs (questions are separated by their options), not the most used one.
- **Source numbers** count only questions that survive, continuing from the last printed number.
- Layout tables in DOCX (no question column header) are skipped.
- De-duplication: exact (stem and options) and near-duplicate (stem similarity >= 92 and the same numbers, and options also similar). Shared stems with different options are kept.
- Duplicates across blocks: the copy from the first block listed is kept; the removed copies are recorded in `Question.also_in` and shown in the source report.
- **Duplicate review**: every removed copy is a `DuplicateRecord` in `ParseReport.duplicates` (copy, kept question, reason, similarity, answer check). The audit step lists them with a **Keep** tick; a ticked copy rejoins the pool with its own answer (`restored` in session state). Answers of a pair are compared by option *text* (`_merge_answers`), so shuffled options are safe; a missing answer on the kept copy is filled in using the kept copy's letters; different answers are flagged on the kept question and in the table.
- **Typed numbering variants** (`39.Which`, `37..`, `30 text`, `1 . text`, `a )x`) and Word lists mixed with typed numbers are handled in `segment()` (`typed_mode`); `(CT)?` is stem text, not an option.
- Pictures and tables count as content in de-duplication (same words over a different figure are kept). The same options in a different order are the same question.

**Generation (generator.py)**
- Sets are disjoint by construction and re-checked (`verify_disjoint`, `verify_unique_openings`).
- The set name (`Set A`) exists only in the UI and file names, never inside the paper.
- **Repeats (optional, `allow_repeats`)**: a block whose pool is smaller than quota x sets is dealt like a deck (reshuffled when it runs out; a set never gets a question twice); blocks with enough questions stay disjoint. Every set is shuffled, and no two sets start with the same question (bipartite matching, `_assign_distinct_openings`). Errors: a set needs `quota` different questions per block, and sets need at least as many different questions as sets.
- **In order (default, checkbox `Take questions in order`, `sequential=True`)**: three phases (`_deal_sequential`, changed 2026-12-03). (1) Each block is cut into chunks of its per-set count in document order (files in upload order); Set A takes the first chunk of every block, Set B the next, and so on, laid out block by block and NOT shuffled. (2) When a block has no unused chunk left, the other blocks go on in order and the exhausted block contributes an earlier chunk: chunks are recombined (a combination is never used twice) and these sets are shuffled (`blockwise` = block by block, default; or all questions; radio `How to arrange the sets made after a block runs out`). (3) When no new combination exists, every block is sampled at random (never the same set twice if avoidable). A set never holds a question twice; every opening question differs (`_assign_distinct_openings`); `_make_papers_differ` guarantees different orders. Untick the box for fully random sets.
- **Mandatory option count** is enforced in `app.py` (`_active_pool`) through `generator.option_problem`: only MCQ with exactly 4 (or 5) options enter the pool. The template instruction text switches to `(a), (b), (c), (d) and (e)` when a paper has 5 options.
- **Answer keys are required**: the upload step lists banks without a key; after extraction each file shows `Answers known x of y`; generation is blocked while an included question has no answer, unless the user ticks `Generate even though some answers are missing` (key shows `?`). Banks that print their own answers need no key. A key `.docx` may hold its table as an embedded Word/Excel object (a picture in the page); `word/embeddings/*.docx|xlsx` is read too. Headings in a key are ignored (only number-answer pairs are read).
- **Many files per block, one key each**: files get unique labels (`Block 1: name.docx`, repeats become `name (2).docx`). Keys are guessed one-to-one (`guess_key_targets`: name similarity plus level words low/easy, moderate/standard/medium, high/hard) and shown in an overview table (block, question file, key); two keys on one file block Extract. After extraction `ParseReport.key_checks` verifies every key (answers in key, questions in file, matched, leftovers) and names a better-fitting file when counts show a swap. Same-sized files cannot be cross-checked from content, so the step 1 table is the safeguard.
- **Answer key per set**: `<file>_AnswerKey.docx` (Word, Arial 12): exam name, `Answer Key`, the set label, then a bordered table `Question No. | Option` (`a`..`e`, `?` when unknown) in paper order. It can be uploaded again as a key. The zip has one top folder (`<exam>_All_Sets/`) with a folder per set (`Set_A/`) holding `<exam>_Set_A_Question_Paper.docx`, `<exam>_Set_A_Answer_Key.docx` (only when at least one answer is known) and `<exam>_Set_A_Sources.txt`. `build_answer_key_txt` (plain text) still exists but the UI and zip use the Word file.
- Randomness: `random.SystemRandom`. Tests pass `random.Random(seed)`.
- Block split: each block is sampled from its own pool. The counts are the same for every set. Block order (upload order) is the order of the questions in an in-order set.
- Capacity errors name each short block and the exact shortfall (with several posts the post name comes first).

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

`DEPLOY.md` has the Streamlit Community Cloud steps (GitHub repo, `app.py`, Python 3.12). `.gitignore` keeps `.venv`, `output/`, `snapshots/` and the user's sample key out of the repo; `QNS.docx` must be committed. The project is now a git repo on branch `main` and the user has connected it to GitHub (as of 2026-12-01). Nothing is confirmed deployed; the user clicks Deploy on share.streamlit.io. The Desktop save only makes sense when the app runs on the user's own PC (on Streamlit Cloud the folder would be on the server).

**Where it can run (the user asked about offline use):**
- **Streamlit Community Cloud** needs internet for every user (the app runs on Streamlit's servers; the browser only shows it). Free apps sleep when idle (about a minute to wake). Uploaded banks are processed on Streamlit's servers and anyone with the link can use the app unless viewers are restricted in Sharing settings. Downloaded `.docx` files open offline in Word.
- **Local, per PC (works offline after first setup):** `run.bat` creates `.venv` and installs `requirements.txt` on first run (needs internet once, Python 3.10+ with PATH), then runs `streamlit run app.py` at `http://localhost:8501`. Copy the project to each PC without `.venv`.
- **Office network (LAN):** `run_server.bat` runs `streamlit run app.py --server.address 0.0.0.0 --server.port 8501 --server.headless true` on one PC. Other PCs open `http://<server-ip>:8501` (the Network URL Streamlit prints; `ipconfig` shows the IP). Needs: a Windows Firewall inbound rule for TCP 8501 (`New-NetFirewallRule -DisplayName "Question Paper Maker" -Direction Inbound -Protocol TCP -LocalPort 8501 -Action Allow -Profile Private`, Administrator PowerShell), the network profile set to Private, a fixed IP (router DHCP reservation) or the PC name, and the server PC awake with the window open. There is no login, so keep it off guest Wi-Fi. Sessions are separate per browser tab.
- Both `.bat` files were added on 2026-12-01 and have not been run yet.

## Reference files

The user's real Pharmacist banks and keys are on the Desktop: `pharmacist (Low level)`, `(standard level)`, `(high level)` (each a `... qp.docx` plus an answer key `.docx`; the high-level key is an embedded object). Useful for regression checks: 20 questions x 4 options each, numeric options such as `22`, `1872`, `6.5`.

## Decisions the user has made

- Output format is the sample paper (`QNS.docx`), not a generic layout.
- Fonts: Arial 12 pt, questions and options; left-aligned. (Was 11 pt until the user asked for 12.)
- Layout asks from the user: no set name in the paper; a gap between a question and its options; options spaced at 1.5 (read as line spacing: confirm if they meant indentation); max 5 questions per page; ROUGH WORK last on an even page; source info goes in a separate text file, not in the paper.
- Default configuration: 4 sets, 25 questions per set, an even split over the blocks (was Easy 10 / Medium 10 / Hard 5), institution `HLL MANAGEMENT ACADEMY`, duration `30 Minutes`.
- Papers must not repeat questions across sets. Default mode is in document order in three phases (asked 2026-12-03): Set A takes the first chunk of each block (the per-set count), laid out block by block and not shuffled, Set B the next chunk, and so on; when a block runs out, the other blocks continue and the chunks are recombined and shuffled (shuffle block by block is the default, or all questions); when nothing new is left, random. Never a question twice in a set, never two identical sets, never two sets with the same opening question. Untick *Take questions in order* for fully random sets.
- **Posts** (exam posts such as Junior Radiographer): several posts from one pool, each with its own sets, questions per set and per-block counts. A later post takes unused questions first; when a block has too few, it is topped up at random with questions earlier posts used (never twice in one paper), the sources file says which post also used them, and the set table shows `Reused from earlier posts`. A post is blocked only when a block is smaller than one set's share.
- **Downloads**: the user's browser/organisation refuses `.zip` downloads (`Couldn't download... contact your organization`), single files work, so the app saves everything to a Downloads folder on every generation. Download buttons use `on_click="ignore"`.
- The user once reported 13 sets returned instead of 15; it could not be reproduced (generator, app and zip all give 15). The export step now shows `Sets generated: <post>: x of y` and generation raises if the count differs.
- Duplicates: the user wants to see every removed duplicate with the question it matches and a checkbox to keep it; the answer of a kept question must stay correct (compared by option text).
- Zip: one top folder, one sub-folder per set (with several posts: one folder per post, then one per set; file names get the post name), each with question paper, answer key and sources file.
- Small pools: the user wants sets to be possible even when the pool is limited (shuffle and reuse), as long as no two sets start with the same question. Strict no-repeat stays the default; the checkbox turns reuse on.
- Every question must have the same number of options (4 or 5 per exam).
- Hosting: the user is considering sharing the app with others and asked about offline use; the answer is local `run.bat` (offline) or `run_server.bat` (office network). Which one they will use is not decided yet.
- The user works on Windows with PowerShell. Their question banks are in `C:\Users\Netcom\Downloads\` (sub-folders `easy`, `medium`, `hard`).

## Known limitations and open items

- **Stale browser session**: a tab opened before a code change can hold an old `ParseReport` (the app copes with a missing `duplicates` list, but press R and extract again to get new features).
- Real papers checked in this work (Desktop folder hr: Radiographer CT, MRI and Senior Radiographer files; the Pharmacist file; Downloads hard/1727460394.pdf) now parse to the expected 50/50/50/50/100/20/100 questions with 4 options each.

- **Downloads folder problem (open):** `hard\1727460394.pdf` and `medium\1727460394.pdf` are the same file, so the later block contributes 0 questions after de-duplication.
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
- Git: the repo exists (branch `main`, connected to GitHub). Commit or push only when the user asks. Do not delete the user's files in Downloads.
- The scratch environment (`venv`, helper scripts, dumps) lives in the session scratchpad, not in the project.
