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
├── exporter.py       # fills the QNS.docx template for each set, ZIP bundling
├── sources.py        # per-set source report and plain-text answer key
├── answerkey.py      # reads answer keys and matches them to questions by number
├── QNS.docx          # the question-paper template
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

## Run the tests

```bash
python -m unittest discover -s tests -v
# or, if pytest is installed
python -m pytest tests -v
```

## Workflow

1. **Upload.** Drop question files into the **Easy**, **Medium** and **Hard** boxes (`.docx`, `.pdf`, `.txt`,
   `.csv`, `.xlsx`; several files per box). Upload the **answer key of every file** under *Answer keys*; each key is
   matched to its file by name (you can change it) and a table shows which key goes with which file. Click
   *Extract questions*. A corrupted or empty file is reported on its own and does not stop the others.
2. **Audit.** Check the per-file summary (questions, answers known, numbering gaps) and the answer-key check
   table. Choose 4 or 5 options per question. Review the pool table and untick anything misparsed or unwanted.
3. **Configure.** Set the number of sets, the questions per set, the Easy/Medium/Hard split, the set labels and
   the exam header. Tick *Allow questions to repeat across sets* if the pool is small. Generation is blocked
   while a chosen question has no answer (unless you tick the override) or the pool is too small.
4. **Export.** Generate the papers, then download for each set: the question paper (`.docx`), its answer key
   (`.docx`, a table) and the source list (`.txt`), or everything as one `.zip`.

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
- **Options stay with their question**, also when they continue on the next page, when options are plain numbers
  (`22`, `1872`, `6.5`) or unlabelled lines, and when page numbers or running headers fall in between.
- **Unwanted text** such as `==========SET-3 ====Submitted on 04.11.2024==========`, separator rows, dates and
  URLs between questions is removed.

## Guarantees

| Constraint | How it is enforced |
|---|---|
| No question in two sets (`Setᵢ ∩ Setⱼ = ∅`) | Pool is shuffled once and sliced into non-overlapping blocks. `verify_disjoint` re-checks after generation. |
| Unique openings | Disjointness makes first questions distinct. `verify_unique_openings` also checks the first two questions. |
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
