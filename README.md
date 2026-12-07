# Question Paper Maker

Upload question banks, audit the extracted question pool, and generate randomized,
disjoint question papers exported as formatted Word (`.docx`) files.

## Folder structure

```
Question Paper Maker/
├── app.py            # Streamlit UI and the four-step workflow (entry point)
├── models.py         # Shared dataclasses (Line, Question, Paper, PaperMeta, ParseReport)
├── readers.py        # File readers: .docx, .pdf, .txt, .csv, .xlsx -> lines
├── parser.py         # Noise removal, question segmentation, cleanup, de-duplication
├── generator.py      # Capacity validation, disjoint random sampling, invariant checks
├── exporter.py       # fills the QNS.docx template for each set, ZIP bundling, saving to Downloads
├── sources.py        # per-set source report and plain-text answer key
├── answerkey.py      # reads answer keys and matches them to questions by number
├── QNS.docx          # the question-paper template
├── run.bat           # double-click launcher for one PC (offline after setup)
├── run_server.bat    # launcher that shares the app on the office network
├── DEPLOY.md         # Streamlit Community Cloud steps
├── requirements.txt  # Pinned dependencies
├── README.md
└── tests/
    └── test_pipeline.py
```

## Setup

Requires Python 3.10 or newer.

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

pip install -r requirements.txt
```

## Run

```bash
streamlit run app.py
```

Then open the URL Streamlit prints (usually http://localhost:8501).

### Run with a double-click (Windows)

- `run.bat` starts the app on this PC. On the first run it creates `.venv` and installs the packages (internet
  needed once, Python 3.10+ with "Add Python to PATH"). After that it works offline at `http://localhost:8501`.
  Keep the black window open while using the app.

## Share on an office network

`run_server.bat` runs the app so other PCs on the same network can open it, without internet.

1. On the PC that will act as the server, double-click `run_server.bat`. It prints a **Network URL** such as
   `http://192.168.1.25:8501` (or run `ipconfig` and use the IPv4 address with `:8501`).
2. Allow the port once, in an Administrator PowerShell:
   `New-NetFirewallRule -DisplayName "Question Paper Maker" -Direction Inbound -Protocol TCP -LocalPort 8501 -Action Allow -Profile Private`
   The network must be set to **Private** in Windows settings.
3. Others open that URL in a browser. Each browser tab is a separate session.
4. To keep the link stable, reserve a fixed IP for the server PC in the router, or share `http://PCNAME:8501`.

The server PC must stay on, awake, with the window open. There is no login: keep it off guest Wi-Fi.

**Internet hosting (Streamlit Community Cloud)** works only with an internet connection, because the app runs on
Streamlit's servers. See `DEPLOY.md`. Downloaded `.docx` files open offline in Word.

## Run the tests

```bash
python -m unittest discover -s tests -v
# or, if pytest is installed
python -m pytest tests -v
```

## Workflow

1. **Upload.** Work in **blocks**. Each block has a name, one or more question files (`.docx`, `.pdf`, `.txt`,
   `.csv`, `.xlsx`) and the **answer key** of those files. Click *Add block* for more blocks (*Remove* drops one).
   If a block has several files, each key is matched to its file by name (you can change it); a table shows which key goes with which file. Click
   *Extract questions*. A corrupted or empty file is reported on its own and does not stop the others.
2. **Audit.** Check the per-file summary (questions, answers known, numbering gaps) and the answer-key check
   table. Choose 4 or 5 options per question. Review the pool table and untick anything misparsed or unwanted.
3. **Configure.** Add one or more **posts**. Each post has its own number of sets, questions per set and number of questions from every block, and the posts are made from the same pool: unused questions first, then (when a block runs out) questions an earlier post used, picked at random and never twice in one paper; the sources file says which. Then set the set labels and
   the exam header. Leave *Take questions in order* ticked (see *In order* below) or untick it for fully random sets, choose how the shuffled sets are arranged (block by block or all questions), and tick *Allow questions to repeat across sets* if the pool is small. Generation is blocked
   while a chosen question has no answer (unless you tick the override) or the pool is too small.
4. **Export.** Generate the papers, then download for each set: the question paper (`.docx`), its answer key
   (`.docx`, a table) and the source list (`.txt`), or everything as one `.zip`: one folder per set (`Set_A/`, `Set_B/` ...), each with the question paper, the answer key and the sources file (with several posts there is one folder per post first).
   The same folders are also **saved to your Downloads folder** when you generate (`<home>/Downloads/<exam>_All_Sets_<date>_<time>`, no other folder in between; tick box above the Generate button; use it if your browser blocks `.zip` downloads). *Open the folder* opens it, *Save again* writes a new dated copy. This server-side folder appears only when you open the app on the same PC that runs it (`localhost`). On any other PC, or on the web, use the download buttons: your browser saves the files in that computer's own Downloads folder, whatever the operating system.

## What the parser removes

- Page numbers (`Page 2 of 9`, `- 3 -`) and running headers or footers repeated across PDF pages
- Section and unit headings (`Part A`, `Unit 1: Mechanics`, `Module 2`, `CHAPTER 3`)
- Instructions and metadata (`Answer all questions`, `Time: 3 hours`, `Max marks: 100`, `Subject code:`)
- Mark and outcome annotations (`[5 marks]`, `(2 x 5 = 10)`, `[CO1, BTL2]`)
- Exact duplicates and near-duplicates (stem similarity ≥ 92%, with identical numbers)
- Original numbering. Papers are renumbered `1, 2, 3…` within each set.

Options and sub-parts stay attached to their parent question. MCQ options are shown as
`(A) (B) (C)…`, and sub-parts as `(a) (b)…`. Options keep their original order.

## Answer keys, options and small pools

- **Removed duplicates.** The audit step has a *Removed duplicates* table: each left-out question next to the question it duplicates (file, number, similarity, reason). Tick *Keep* to bring one back. Answers of the two copies are compared by option text, so a copy with shuffled options still gets the right answer; pairs with different answers are marked ⚠.
- **In order.** With *Take questions in order* (default) each block is read in document order and sets are made in three steps:
  1. *In order:* Set A takes the first group of questions of every block (the number you chose for that block), laid out block by block; Set B takes the next group, and so on. These sets are not shuffled.
  2. *A block runs out:* the other blocks go on in order, while the exhausted block's earlier groups are recombined with them and shuffled (a combination is never used twice). Choose *Shuffle block by block* (a block's questions stay together; block order and order inside a block change) or *Shuffle all questions*.
  3. *Nothing new left:* every block is sampled at random.
  A set never holds a question twice, no two sets are the same and no two start with the same question. The answer key follows each paper's order.
- **Posts.** Add a post for each exam post (for example Junior Radiographer): each has its own number of sets, questions per set and questions from every block, and its own optional paper title. Posts are made one after the other from the same pool: a post takes questions no earlier post used; when a block has too few, it is topped up at random with questions earlier posts used (never twice in one paper). The sources file says which post also used such a question, and the table in step 3 shows how many were reused. With several posts, file names and zip folders include the post name.

- **Answer keys.** Upload the key of every question file under *Answer keys* and check the key-to-file table.
  Lines like `1. B`, `Q2: C`, `3-D 4-A`, options as numbers (`5 - 2`) and two-column tables (Word, Excel, CSV, PDF)
  are read. Each answer goes to the question with the same number in that bank.
- **Options per question.** Pick 4 or 5 in the audit step. Questions that do not have exactly that many options
  are left out (and say why). *Don't enforce* keeps everything.
- **Small pools.** Tick *Allow questions to repeat across sets* to make any number of sets from a limited pool.
  Questions are reused only as much as needed, each set is shuffled, a set never holds a question twice and
  no two sets start with the same question.
- **Answer keys are required.** Every question bank needs its key (a bank that prints `Correct Option - 2` under
  each question does not). Keys may be tables with headings, and Word keys pasted as embedded objects are read.
  Generation is blocked while an included question has no answer, unless you tick the override.
- **Several files per folder.** Each question file gets its own key. The upload step shows which key goes with which
  file, and after extraction every key is checked (answers in the key, questions in the file, matches, leftovers).
- **Unlabelled and merged options.** Word-list options with no typed label are read as options even when the question has no `?`. If a question has 3 options and one holds the next option's label (`1947 d.1945`), it is split into two and flagged in the audit (`two options were typed on one line and were split: check them`). Merged options without a letter, or in a question that already has 4 options, are not repaired: correct the file or untick the question.
- **Options stay with their question**, also when they continue on the next page, when options are plain numbers
  (`22`, `1872`, `6.5`) or unlabelled lines, and when page numbers or running headers fall in between.
- **Different layouts.** Numbers glued to the text (`39.Which`), missing dots (`30 text`), spaces before the label's dot or bracket (`1 . text`, `a )x`), Word lists mixed with typed numbers, options on one line and wrapped stems (`(CT)?`) are recognised.
- **Unwanted text** such as `==========SET-3 ====Submitted on 04.11.2024==========`, separator rows, dates and
  URLs between questions is removed.

## Guarantees

| Constraint | How it is enforced |
|---|---|
| No question in two sets (`Setᵢ ∩ Setⱼ = ∅`) | Random mode: the pool is shuffled once and sliced into non-overlapping groups; in-order mode: groups are taken in order. `verify_disjoint` re-checks after generation. When a pool is too small and reuse applies, a set still never holds a question twice and no two sets are identical. |
| Unique openings | Disjointness makes first questions distinct. `verify_unique_openings` also checks the first two questions. Recombined or random sets are matched to openings no other set (or earlier post) uses. |
| Capacity | `sets × per_set` is compared with the available pool before anything is generated. |
| Randomness | `random.SystemRandom` (OS entropy) for selection and for ordering within each set. |

## Word output

Each set is built from the `QNS.docx` question-paper template: institution, exam name, candidate
block, instructions, a blank page, the questions, then the ROUGH WORK page.

- Questions and options are Arial 12 pt, left-aligned. Questions are numbered `1.`, `2.` ... and options
  `a.`, `b.` ... (restarting for every question).
- There is a gap between a question and its options, and the options are set at 1.5 line spacing.
- A page holds at most five questions. The ROUGH WORK page comes last and always on an even page number
  (Word adds a blank page when needed).
- Pictures (in the question or in the options), "match the following" tables and right-to-left text
  (Arabic, Urdu) are written into the paper.
- The paper never names its set. The set only appears in the file name (`Mid_Term_Set_A.docx`).

For every set an `..._AnswerKey.docx` (a Question No. / Option table, in the order of the paper) is also available when answers are
known, from an uploaded answer key or from the bank itself (`Correct Option - 2`).

For every set a `..._Sources.txt` is also available: for each question, the document it was taken from
and its question number in that document, plus the duplicates that were removed. It is not part of the paper.

## Limitations

- **Scanned PDFs** have no text layer and are rejected with a message. Run OCR first, or upload the source `.docx` or `.txt`.
- **Legacy `.doc`** files are not supported. Save them as `.docx`.
- **PDF tables** are kept as tables only when they have ruled lines; borderless tables are read as plain text. Pictures are taken from the page, so check their position (flagged in the audit).
- **Vector drawings and EMF/WMF pictures** are not extracted.
- **Password-protected PDFs** must be unlocked before upload.
- Near-duplicate detection is text-based. Two questions with different meanings but almost identical wording (and the same numbers) will be merged. Review the audit table for these.
