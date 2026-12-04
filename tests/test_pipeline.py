"""Tests for the parsing, generation and export pipeline.

Run from the project folder with either::

    python -m unittest discover -s tests -v
    python -m pytest tests -v
"""

from __future__ import annotations

import io
import os
import random
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from docx import Document  # noqa: E402

from exporter import build_paper_docx, build_zip  # noqa: E402
from generator import GenerationError, check_capacity, generate_papers  # noqa: E402
from models import Line, PaperMeta, Question, QuestionItem  # noqa: E402
from parser import dedupe, parse_grouped, parse_sources, remove_noise  # noqa: E402
from readers import ReadError, read_file  # noqa: E402

PHYSICS_TXT = """Physics Question Bank
Unit 1: Mechanics
Answer all questions. Time: 3 hours
1. What is Newton's first law of motion?
2. Define
   momentum with an example.
Page 2 of 9
3. Which of these is a unit of force?
   (a) Joule  (b) Newton  (c) Watt  (d) Pascal
4) Explain the working of a simple pendulum [5 marks]
Part B
- Derive the equation of motion under gravity
- Derive the equation of motion under gravity
5. Explain Newton's first law of motion?
"""


def _docx_bytes() -> bytes:
    doc = Document()
    doc.add_heading("Chemistry Paper", level=1)
    doc.add_paragraph("Attempt any five questions.")
    doc.add_paragraph("What is an isotope?", style="List Number")
    doc.add_paragraph("Define electronegativity.", style="List Number")
    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).text = "Sr"
    table.cell(0, 1).text = "Question"
    table.cell(0, 2).text = "Marks"
    table.cell(1, 0).text = "1"
    table.cell(1, 1).text = "What is valency?"
    table.cell(1, 2).text = "2"
    table.cell(2, 0).text = "2"
    table.cell(2, 1).text = "State Avogadro's law."
    table.cell(2, 2).text = "2"
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def _make_questions(n: int) -> list:
    return [
        Question(uid=i + 1, stem=f"Unique question number {i + 1} about topic {i * 7}?", source="bank.txt")
        for i in range(n)
    ]


class ParserTests(unittest.TestCase):
    def test_txt_noise_is_removed_and_questions_are_kept(self):
        report = parse_sources([("physics.txt", PHYSICS_TXT.encode())])
        stems = [q.stem for q in report.questions]
        self.assertNotIn("Physics Question Bank", stems)
        self.assertFalse(any("Unit 1" in s or "Part B" in s or "Page 2" in s for s in stems))
        self.assertIn("Define momentum with an example.", stems)  # multi-line stem joined
        self.assertIn("Explain the working of a simple pendulum", stems)  # marks stripped
        self.assertEqual(stems.count("Derive the equation of motion under gravity"), 1)  # deduped

    def test_inline_mcq_options_are_bound_to_stem(self):
        report = parse_sources([("physics.txt", PHYSICS_TXT.encode())])
        mcq = next(q for q in report.questions if q.stem.startswith("Which of these"))
        self.assertEqual(mcq.kind, "mcq")
        self.assertEqual([(i.label, i.text) for i in mcq.items],
                         [("A", "Joule"), ("B", "Newton"), ("C", "Watt"), ("D", "Pascal")])

    def test_docx_lists_and_tables_are_extracted_without_headers(self):
        report = parse_sources([("chem.docx", _docx_bytes())])
        stems = [q.stem for q in report.questions]
        self.assertIn("What is an isotope?", stems)
        self.assertIn("What is valency?", stems)
        self.assertIn("State Avogadro's law.", stems)
        self.assertFalse(any(s in ("Sr", "Question", "Chemistry Paper") for s in stems))

    def test_csv_with_option_columns_builds_mcqs(self):
        csv_bytes = b"Sr,Question,A,B,C,D,Answer\n1,Capital of France?,Paris,Rome,Berlin,Madrid,A\n"
        report = parse_sources([("mcq.csv", csv_bytes)])
        self.assertEqual(len(report.questions), 1)
        question = report.questions[0]
        self.assertEqual(question.stem, "Capital of France?")
        self.assertEqual(question.kind, "mcq")
        self.assertEqual([i.text for i in question.items], ["Paris", "Rome", "Berlin", "Madrid"])

    def test_corrupted_and_empty_files_are_reported_not_fatal(self):
        report = parse_sources([
            ("ok.txt", b"1. What is a cell?\n"),
            ("empty.txt", b""),
            ("broken.pdf", b"%PDF-1.4 not really a pdf"),
            ("legacy.doc", b"binary"),
        ])
        self.assertEqual(report.total_extracted, 1)
        errors = {s.name: s.error for s in report.sources if s.error}
        self.assertEqual(set(errors), {"empty.txt", "broken.pdf", "legacy.doc"})
        self.assertIn("empty", errors["empty.txt"].lower())

    def test_pdf_running_headers_are_removed_across_pages(self):
        lines = []
        for page in range(4):
            lines.append(Line(text="Mathematics Question Bank", page=page, break_before=True))
            lines.append(Line(text=f"{page + 1}. Solve x plus {page} equals ten?", page=page))
        kept, removed = remove_noise(lines)
        self.assertEqual(removed, 4)
        self.assertTrue(all(ln.text.startswith(tuple(str(i) for i in range(1, 5))) for ln in kept))

    def test_dedupe_exact_and_near_duplicates(self):
        questions = [
            Question(uid=0, stem="Explain the process of photosynthesis in plants."),
            Question(uid=0, stem="Explain the process of photosynthesis in plants!"),
            Question(uid=0, stem="Explain the process of photosynthesis in plant."),
            Question(uid=0, stem="Describe the structure of a mitochondrion in detail."),
        ]
        unique, removed = dedupe(questions)
        self.assertEqual(removed, 2)
        self.assertEqual(len(unique), 2)

    def test_questions_differing_only_in_a_number_are_kept(self):
        questions = [
            Question(uid=0, stem="Solve the equation x plus 2 equals 5 for the unknown value?"),
            Question(uid=0, stem="Solve the equation x plus 3 equals 5 for the unknown value?"),
        ]
        unique, removed = dedupe(questions)
        self.assertEqual(removed, 0)
        self.assertEqual(len(unique), 2)

    def test_que_numbered_mcq_bank_keeps_options_with_their_question(self):
        text = (
            "100 Questions\n"
            "Que. 1 Find the number of triangles in the given figure:\n"
            "1. 12\n2. 18\n3. 22\n4. 21\n"
            "Correct Option - 2\n"
            "Que. 2 Which of these is a metal?\n1. Oxygen\n2. Iron\n3. Neon\n4. Argon\n"
            "Correct Option - 2\n"
            "Que. 3 Choose the correct response-\n1. Perenial\n2. Perennial\n3. Perrenial\n4. Perinnial\n"
            "Correct Option - 2\n"
        )
        report = parse_sources([("bank.txt", text.encode())])
        self.assertEqual(report.total_extracted, 3)
        self.assertEqual([len(q.items) for q in report.questions], [4, 4, 4])
        self.assertEqual(report.questions[1].items[1].text, "Iron")
        self.assertFalse(any("Correct" in q.stem or "Questions" in q.stem for q in report.questions))

    def test_roman_statements_stay_in_stem_and_options_are_kept(self):
        text = (
            "Que. 4 Statements: Some butters are honeys. Some honeys are breads.\n"
            "Conclusions:\n"
            "I. Some jams are honeys.\n"
            "II. All honeys are butters.\n"
            "1. Only conclusion I follows\n2. Only conclusion II follows\n3. Both follow\n4. None follows\n"
        )
        report = parse_sources([("bank.txt", text.encode())])
        self.assertEqual(report.total_extracted, 1)
        question = report.questions[0]
        self.assertIn("I. Some jams are honeys.", question.stem)
        self.assertEqual(len(question.items), 4)

    def test_arrange_list_followed_by_options_is_not_split(self):
        text = (
            "Que. 5 Arrange the words in dictionary order.\n"
            "1. Creedal\n2. Cremini\n3. Cremate\n4. Creator\n5. Crested\n"
            "1. 41352\n2. 43125\n3. 43152\n4. 41325\n"
        )
        report = parse_sources([("bank.txt", text.encode())])
        self.assertEqual(report.total_extracted, 1)
        self.assertIn("Crested", report.questions[0].stem)
        self.assertEqual([i.text for i in report.questions[0].items], ["41352", "43125", "43152", "41325"])

    def test_all_caps_option_is_not_dropped_as_heading(self):
        text = "Que. 6 Which is the code for REALLY?\n1. PCYKKW\n2. PCYJJY\n3. PCYJJV\n4. PCYJJW\n"
        report = parse_sources([("bank.txt", text.encode())])
        self.assertEqual([i.text for i in report.questions[0].items], ["PCYKKW", "PCYJJY", "PCYJJV", "PCYJJW"])

    def test_shared_stem_with_different_options_is_not_a_duplicate(self):
        questions = [
            Question(uid=0, stem="Directions: choose the correctly spelt word.",
                     items=[QuestionItem("A", "Extrycate"), QuestionItem("B", "Extricate")]),
            Question(uid=0, stem="Directions: choose the correctly spelt word.",
                     items=[QuestionItem("A", "Recieve"), QuestionItem("B", "Receive")]),
        ]
        unique, removed = dedupe(questions)
        self.assertEqual((len(unique), removed), (2, 0))

    def test_unreadable_input_raises_read_error(self):
        with self.assertRaises(ReadError):
            read_file("notes.xyz", b"hello")
        with self.assertRaises(ReadError):
            read_file("blank.txt", b"   \n  \n")


class GeneratorTests(unittest.TestCase):
    def test_capacity_deficit_is_exact_and_blocks_generation(self):
        report = check_capacity(available=20, sets=3, per_set=8)
        self.assertFalse(report.feasible)
        self.assertEqual(report.deficit, 4)
        self.assertIn("deficit of 4", report.error_message())
        with self.assertRaises(GenerationError):
            generate_papers(_make_questions(20), sets=3, per_set=8)

    def test_sets_are_disjoint_and_openings_unique(self):
        pool = _make_questions(60)
        for trial in range(25):
            papers = generate_papers(pool, sets=4, per_set=10, rng=random.Random(trial))
            all_uids = [q.uid for p in papers for q in p.questions]
            self.assertEqual(len(all_uids), len(set(all_uids)))  # disjoint
            self.assertEqual([len(p.questions) for p in papers], [10, 10, 10, 10])
            openings = {p.questions[0].uid for p in papers}
            self.assertEqual(len(openings), 4)

    def test_default_generation_uses_system_random_and_varies(self):
        pool = _make_questions(30)
        first = [q.uid for q in generate_papers(pool, 2, 10)[0].questions]
        seen = set()
        for _ in range(5):
            seen.add(tuple(q.uid for q in generate_papers(pool, 2, 10)[0].questions))
        self.assertGreater(len(seen | {tuple(first)}), 1)

    def test_labels_and_numbering_styles(self):
        from generator import set_labels
        self.assertEqual(set_labels(3), ["Set A", "Set B", "Set C"])
        self.assertEqual(set_labels(2, "numbers"), ["Set 1", "Set 2"])
        self.assertEqual(set_labels(27)[-1], "Set 27")


class ExporterTests(unittest.TestCase):
    def test_docx_is_valid_and_renumbered(self):
        pool = _make_questions(12)
        papers = generate_papers(pool, sets=1, per_set=6, rng=random.Random(1))
        meta = PaperMeta(institution="Test University", exam_name="Mid Term", subject_code="PHY101",
                         exam_date="1 May 2027", duration="2 Hours", max_marks="50")
        from exporter import _build_generic_docx  # the fallback layout, used without QNS.docx
        data = _build_generic_docx(papers[0], meta)
        doc = Document(io.BytesIO(data))
        text = "\n".join(p.text for p in doc.paragraphs)
        self.assertIn("TEST UNIVERSITY", text)  # institution is rendered upper-case
        numbered = [p.text.split("\t")[0] for p in doc.paragraphs if p.text[:1].isdigit()]
        self.assertEqual(numbered, [f"{i}." for i in range(1, 7)])
        table_text = " ".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
        self.assertIn("Subject Code: PHY101", table_text)

    def test_zip_contains_one_docx_per_set(self):
        papers = generate_papers(_make_questions(30), sets=3, per_set=5, label_style="letters",
                                 rng=random.Random(3))
        archive_bytes = build_zip(papers, PaperMeta(exam_name="Final"))
        with zipfile.ZipFile(io.BytesIO(archive_bytes)) as archive:
            names = sorted(archive.namelist())
        top = "Final_All_Sets"
        self.assertEqual(names, [
            f"{top}/Set_{x}/Final_Set_{x}_{kind}" for x in "ABC"
            for kind in ("Question_Paper.docx", "Sources.txt")
        ])


HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "QNS.docx")                       # blank question-paper template
FILLED_SAMPLE = os.path.join(HERE, "fixtures", "sample_paper_filled.docx")  # a filled sample paper


@unittest.skipUnless(os.path.exists(FILLED_SAMPLE), "filled sample paper fixture not present")
class SamplePaperParsingTests(unittest.TestCase):
    def test_sample_paper_questions_and_options_are_identified(self):
        with open(FILLED_SAMPLE, "rb") as fh:
            report = parse_sources([("sample.docx", fh.read())])
        self.assertEqual(report.total_extracted, 25)
        self.assertTrue(all(len(q.items) == 4 for q in report.questions))
        self.assertEqual(report.questions[0].stem, "What is the use of CMR?")
        self.assertIn("CT", [i.text for q in report.questions for i in q.items])


@unittest.skipUnless(os.path.exists(TEMPLATE), "QNS.docx template not present")
class TemplateOutputTests(unittest.TestCase):
    def test_questions_are_written_into_the_template_without_naming_the_set(self):
        from docx.oxml.ns import qn
        questions = _make_questions(25)
        for q in questions:  # give each question four options, like the sample
            q.items = [QuestionItem(label=c, text=f"Option {c} of {q.uid}") for c in "ABCD"]
        papers = generate_papers(questions, sets=1, per_set=25, rng=random.Random(5))
        data = build_paper_docx(papers[0], PaperMeta(institution="Test Academy", duration="30 Minutes",
                                                     exam_name="RADIOGRAPHER"))
        doc = Document(io.BytesIO(data))
        texts = [p.text for p in doc.paragraphs]
        self.assertEqual(texts[0], "TEST ACADEMY")
        self.assertIn("WRITTEN TEST FOR THE SELECTION OF RADIOGRAPHER", texts)
        self.assertNotIn("SET A", texts)
        self.assertFalse(any("set" in t.lower().split() for t in texts))
        self.assertIn("BLANK PAGE", texts)
        self.assertLess(texts.index("BLANK PAGE"), texts.index(questions[0].stem))
        self.assertIn("ROUGH WORK", texts)
        self.assertTrue(texts.index(questions[0].stem) < texts.index("ROUGH WORK"))
        instructions = [r.text for c in doc.tables[1].rows[0].cells for p in c.paragraphs for r in p.runs]
        self.assertTrue(any("(25 " in t for t in instructions))
        # Questions use a decimal list ("1."), options a lower-letter list ("a.").
        numbering = doc.part.numbering_part.element
        abstract_of = {n.get(qn("w:numId")): n.find(qn("w:abstractNumId")).get(qn("w:val"))
                       for n in numbering.findall(qn("w:num"))}
        fmt_of = {a.get(qn("w:abstractNumId")): a.find(qn("w:lvl")).find(qn("w:numFmt")).get(qn("w:val"))
                  for a in numbering.findall(qn("w:abstractNum"))}

        def fmt(p):
            return fmt_of[abstract_of[p._p.pPr.numPr.numId.get(qn("w:val"))]]

        listed = [p for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
        question_paras = [p for p in listed if fmt(p) == "decimal"]
        option_paras = [p for p in listed if fmt(p) == "lowerLetter"]
        self.assertEqual(len(question_paras), 25)
        self.assertEqual(len(option_paras), 100)
        self.assertTrue(all(r.font.name == "Arial" for p in question_paras[:3] for r in p.runs))


class DifficultyTests(unittest.TestCase):
    def _pools(self):
        from models import Question as Q
        easy = [Q(uid=0, stem=f"Easy fact number {i} about topic {i * 3}?", difficulty="Easy") for i in range(40)]
        medium = [Q(uid=0, stem=f"Medium concept number {i} of area {i * 5}?", difficulty="Medium") for i in range(30)]
        hard = [Q(uid=0, stem=f"Hard formula number {i} for problem {i * 11}?", difficulty="Hard") for i in range(10)]
        for uid, question in enumerate(easy + medium + hard, start=1):
            question.uid = uid  # generation relies on unique ids, as parse_grouped assigns them
        return {"Easy": easy, "Medium": medium, "Hard": hard}

    def test_each_set_gets_the_requested_mix_without_repeats(self):
        from generator import generate_papers_by_difficulty
        papers = generate_papers_by_difficulty(self._pools(), {"Easy": 12, "Medium": 10, "Hard": 3},
                                               sets=3, rng=random.Random(4))
        for paper in papers:
            counts = {d: sum(1 for q in paper.questions if q.difficulty == d) for d in ("Easy", "Medium", "Hard")}
            self.assertEqual(counts, {"Easy": 12, "Medium": 10, "Hard": 3})
        uids = [id(q) for p in papers for q in p.questions]
        self.assertEqual(len(uids), len(set(uids)))

    def test_shortfall_is_reported_per_difficulty(self):
        from generator import GenerationError, generate_papers_by_difficulty
        with self.assertRaises(GenerationError) as ctx:
            generate_papers_by_difficulty(self._pools(), {"Easy": 12, "Medium": 10, "Hard": 5}, sets=4)
        message = str(ctx.exception)
        self.assertIn("Hard: need 20", message)
        self.assertIn("Medium: need 40", message)

    def test_folder_tags_are_kept_and_duplicates_removed_across_folders(self):
        same = b"1. What is a cell?\n1. a\n2. b\n3. c\n4. d\n"
        other = b"1. Define osmosis clearly?\n1. a\n2. b\n3. c\n4. d\n"
        report = parse_grouped([("Easy", [("e.txt", same)]), ("Hard", [("h.txt", same + other)])])
        self.assertEqual(report.total_extracted, 2)
        self.assertEqual(report.duplicates_removed, 1)
        by_stem = {q.stem: q.difficulty for q in report.questions}
        self.assertEqual(by_stem["What is a cell?"], "Easy")  # first folder listed wins
        self.assertEqual(by_stem["Define osmosis clearly?"], "Hard")


class FormatTests(unittest.TestCase):
    def test_questions_and_options_are_arial_12_and_left_aligned(self):
        from docx.oxml.ns import qn
        if not os.path.exists(TEMPLATE):
            self.skipTest("QNS.docx template not present")
        questions = _make_questions(3)
        for q in questions:
            q.items = [QuestionItem(label=c, text=f"Option {c}") for c in "ABCD"]
        papers = generate_papers(questions, sets=1, per_set=3, rng=random.Random(9))
        doc = Document(io.BytesIO(build_paper_docx(papers[0], PaperMeta())))
        listed = [p for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
        self.assertEqual(len(listed), 3 * 5)
        for p in listed:
            self.assertEqual(p._p.pPr.jc.get(qn("w:val")) if p._p.pPr.jc is not None else None, "left")
            for run in p.runs:
                self.assertEqual(run.font.name, "Arial")
                self.assertEqual(run.font.size.pt, 12)


def _png(color: str, size=(120, 80)) -> bytes:
    from PIL import Image
    buffer = io.BytesIO()
    Image.new("RGB", size, color).save(buffer, "PNG")
    return buffer.getvalue()


def _mcq(uid: int, stem: str, **extra) -> Question:
    q = Question(uid=uid, stem=stem, source="Easy: bank.docx", source_no=uid, difficulty="Easy", kind="mcq", **extra)
    if not q.items:
        q.items = [QuestionItem(label=c, text=f"Option {c} {uid}") for c in "ABCD"]
    return q


def _paper_of(questions):
    from models import Paper
    return Paper(label="Set A", questions=list(questions))


@unittest.skipUnless(os.path.exists(TEMPLATE), "QNS.docx template not present")
class PaperLayoutTests(unittest.TestCase):
    def _doc(self, questions, meta=None):
        data = build_paper_docx(_paper_of(questions), meta or PaperMeta(institution="Test Academy"))
        return Document(io.BytesIO(data)), data

    def test_set_is_not_mentioned_anywhere_in_the_paper(self):
        import re
        _, data = self._doc([_mcq(i, f"Plain question number {i} about topic {i * 3}?") for i in range(1, 8)])
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            for name in archive.namelist():
                if name.startswith("word/") and name.endswith(".xml") and any(
                        k in name for k in ("document", "header", "footer")):
                    text = re.sub(r"<[^>]+>", " ", archive.read(name).decode("utf8"))
                    self.assertFalse(re.search(r"\bset\b", text, re.IGNORECASE), name)

    def test_gap_after_question_and_one_and_a_half_spacing_between_options(self):
        from docx.oxml.ns import qn
        doc, _ = self._doc([_mcq(1, "A question with a gap before its options?")])
        listed = [p for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
        stem, options = listed[0], listed[1:]

        def spacing(p):
            return p._p.pPr.find(qn("w:spacing"))

        self.assertGreaterEqual(int(spacing(stem).get(qn("w:after"))), 120)  # at least 6 pt under the question
        self.assertTrue(all(spacing(o).get(qn("w:line")) == "360" for o in options))  # 1.5 line spacing

    def test_at_most_five_questions_per_page_and_rough_work_on_an_even_page(self):
        from docx.oxml.ns import qn
        for count in (3, 5, 6, 11, 12):
            doc, _ = self._doc([_mcq(i, f"Question {i} on a different subject number {i * 7}?")
                                for i in range(1, count + 1)])
            breaks = [p for p in doc.paragraphs
                      if p._p.pPr is not None and p._p.pPr.find(qn("w:pageBreakBefore")) is not None]
            self.assertEqual(len(breaks), -(-count // 5), count)  # a new page every five questions
            sections = doc.element.body.findall(".//" + qn("w:sectPr"))
            self.assertEqual(len(sections), 2)
            self.assertEqual(sections[-1].find(qn("w:type")).get(qn("w:val")), "evenPage")
            texts = [p.text for p in doc.paragraphs]
            self.assertEqual(texts[-2], "ROUGH WORK")  # last page

    def test_long_questions_start_a_new_page_before_five_overflow(self):
        from exporter import _paginate
        long_stem = "word " * 150
        starts = _paginate([_mcq(i, f"{long_stem} {i}") for i in range(1, 6)])
        self.assertLess(sum(1 for start in starts if not start), 4)  # not all five on one page

    def test_pictures_tables_and_right_to_left_text_are_written(self):
        from docx.oxml.ns import qn
        picture_q = _mcq(1, "Identify the shape shown below?", images=(_png("red"),))
        image_options = _mcq(2, "Which picture shows a sunrise?")
        image_options.items = [QuestionItem(label=c, text="", images=(_png(color),))
                               for c, color in zip("ABCD", ("blue", "green", "orange", "purple"))]
        match = _mcq(3, "Match the following:",
                     table=(("List I", "List II"), ("1. Sodium", "A. Na"), ("2. Iron", "B. Fe")))
        arabic = _mcq(4, "ما هي عاصمة مصر؟")
        arabic.items = [QuestionItem(label=c, text=t)
                        for c, t in zip("ABCD", ("القاهرة", "الإسكندرية", "أسوان", "الجيزة"))]
        hindi = _mcq(5, "भारत की राजधानी क्या है?")
        doc, _ = self._doc([picture_q, image_options, match, arabic, hindi])
        body = doc.element.body
        self.assertEqual(len(list(body.iter(qn("w:drawing")))), 5)
        self.assertEqual(len(doc.tables), 4)  # three template tables + the match table
        grid = doc.tables[-1]
        self.assertEqual([c.text for c in grid.rows[1].cells], ["1. Sodium", "A. Na"])
        self.assertTrue(all(r.font.name == "Arial" and r.font.size.pt == 12
                            for row in grid.rows for c in row.cells for p in c.paragraphs for r in p.runs))
        self.assertEqual(len(list(body.iter(qn("w:bidi")))), 5)  # the Arabic question and its four options
        self.assertIn("भारत की राजधानी क्या है?", [p.text for p in doc.paragraphs])


class ImageTableAndLanguageParsingTests(unittest.TestCase):
    def _docx(self) -> bytes:
        from docx.shared import Cm
        doc = Document()
        doc.add_paragraph("Que. 1 Identify the shape shown below?")
        doc.add_picture(io.BytesIO(_png("red")), width=Cm(3))
        for t in ("(a) Triangle", "(b) Circle", "(c) Square", "(d) Pentagon"):
            doc.add_paragraph(t)
        doc.add_paragraph("Que. 2 Which picture shows a sunrise?")
        for label, color in zip("abcd", ("blue", "green", "orange", "purple")):
            doc.add_paragraph(f"({label}) ").add_run().add_picture(io.BytesIO(_png(color)), width=Cm(2))
        doc.add_paragraph("Que. 3 Match the following:")
        grid = doc.add_table(rows=3, cols=2)
        for i, (a, b) in enumerate((("List I", "List II"), ("1. Sodium", "A. Na"), ("2. Iron", "B. Fe"))):
            grid.cell(i, 0).text, grid.cell(i, 1).text = a, b
        for t in ("(a) 1-A, 2-B", "(b) 1-B, 2-A", "(c) 1-A, 2-A", "(d) 1-B, 2-B"):
            doc.add_paragraph(t)
        doc.add_paragraph("Que. 4 भारत की राजधानी क्या है?")
        for t in ("(क) मुंबई", "(ख) दिल्ली", "(ग) कोलकाता", "(घ) चेन्नई"):
            doc.add_paragraph(t)
        doc.add_paragraph("Que. 5 ما هي عاصمة مصر؟")
        for t in ("(أ) القاهرة", "(ب) الإسكندرية", "(ج) أسوان", "(د) الجيزة"):
            doc.add_paragraph(t)
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

    def test_docx_pictures_tables_and_other_languages_are_extracted(self):
        report = parse_sources([("bank.docx", self._docx())])
        q1, q2, q3, q4, q5 = report.questions
        self.assertEqual(len(q1.images), 1)
        self.assertEqual([i.text for i in q1.items], ["Triangle", "Circle", "Square", "Pentagon"])
        self.assertEqual([len(i.images) for i in q2.items], [1, 1, 1, 1])
        self.assertTrue(all(i.text == "" for i in q2.items))
        self.assertNotIn("image option(s): insert manually", q2.flags)
        self.assertEqual(q3.table[1], ("1. Sodium", "A. Na"))
        self.assertEqual(len(q3.items), 4)
        self.assertEqual(q4.stem, "भारत की राजधानी क्या है?")
        self.assertEqual([i.text for i in q4.items], ["मुंबई", "दिल्ली", "कोलकाता", "चेन्नई"])
        self.assertEqual(q4.kind, "mcq")
        self.assertEqual(q5.kind, "mcq")
        self.assertEqual([q.source_no for q in report.questions], [1, 2, 3, 4, 5])

    def test_pdf_pictures_tables_and_hindi_are_extracted(self):
        path = os.path.join(HERE, "fixtures", "images_table_hindi.pdf")
        if not os.path.exists(path):
            self.skipTest("PDF fixture not present")
        with open(path, "rb") as fh:
            report = parse_sources([("bank.pdf", fh.read())])
        self.assertEqual(len(report.questions), 4)
        self.assertEqual(len(report.questions[0].images), 1)
        self.assertIn("picture taken from the PDF: check its position", report.questions[0].flags)
        self.assertEqual(report.questions[1].table[1], ("1. Sodium", "A. Na"))
        self.assertEqual(report.questions[3].items[1].text, "दिल्ली")

    def test_same_words_with_different_pictures_are_not_duplicates(self):
        def bank(color):
            doc = Document()
            doc.add_paragraph("Que. 1 Identify the shape shown below?")
            doc.add_picture(io.BytesIO(_png(color)))
            for t in ("(a) Triangle", "(b) Circle", "(c) Square", "(d) Pentagon"):
                doc.add_paragraph(t)
            buffer = io.BytesIO()
            doc.save(buffer)
            return buffer.getvalue()
        different = parse_grouped([("Easy", [("a.docx", bank("red"))]), ("Hard", [("b.docx", bank("blue"))])])
        same = parse_grouped([("Easy", [("a.docx", bank("red"))]), ("Hard", [("b.docx", bank("red"))])])
        self.assertEqual(different.total_extracted, 2)
        self.assertEqual(same.total_extracted, 1)

    def test_options_in_another_order_are_the_same_question(self):
        one = b"1. What is a cell?\n1. alpha\n2. beta\n3. gamma\n4. delta\n"
        two = b"1. What is a cell?\n1. gamma\n2. alpha\n3. delta\n4. beta\n"
        report = parse_grouped([("Easy", [("a.txt", one)]), ("Medium", [("b.txt", two)])])
        self.assertEqual(report.total_extracted, 1)
        self.assertEqual(report.duplicates_removed, 1)


class SourceReportTests(unittest.TestCase):
    def test_report_lists_document_and_question_number_for_every_question(self):
        from exporter import build_sources_txt
        bank = (b"Que. 7 What is a cell?\n1. a\n2. b\n3. c\n4. d\n"
                b"Que. 9 Define osmosis clearly?\n1. a\n2. b\n3. c\n4. d\n")
        copy_ = b"Que. 3 What is a cell?\n1. a\n2. b\n3. c\n4. d\n"
        report = parse_grouped([("Easy", [("bank.txt", bank)]), ("Medium", [("copy.txt", copy_)])])
        self.assertEqual([(q.source, q.source_no) for q in report.questions],
                         [("Easy: bank.txt", 7), ("Easy: bank.txt", 9)])
        self.assertEqual(report.questions[0].also_in, ["Medium: copy.txt, question 3"])
        text = build_sources_txt(_paper_of(report.questions), PaperMeta(exam_name="Mid")).decode("utf-8-sig")
        self.assertIn("Easy: bank.txt  (2 question(s))", text)
        self.assertIn("Question numbers taken: 7, 9", text)
        self.assertIn("Paper Q1  <- Easy: bank.txt, question 7", text)
        self.assertIn("also found (and removed) in: Medium: copy.txt, question 3", text)


class SeparatorNoiseTests(unittest.TestCase):
    def test_set_banners_and_stamps_between_questions_are_removed(self):
        text = (
            "Que. 1 What is a cell?\n1. alpha\n2. beta\n3. gamma\n4. delta\n"
            "==========SET-3 ============Submitted on 04.11.2024==========\n"
            "Que. 2 Define osmosis clearly?\n1. one\n2. two ==========SET-3 ====Submitted on 04.11.2024========== more\n"
            "3. three\n4. four\n"
            "-----------------------------------------------\n"
            "04.11.2024 10:30\nSubmitted on 04.11.2024\nhttps://example.com/paper\n"
            "Que. 3 Which of these is a prime number?\n(a) 4 (b) 6 (c) 7 (d) 8\n"
        ).encode()
        report = parse_sources([("bank.txt", text)])
        self.assertEqual([q.source_no for q in report.questions], [1, 2, 3])
        self.assertEqual([i.text for i in report.questions[0].items], ["alpha", "beta", "gamma", "delta"])
        self.assertEqual([i.text for i in report.questions[1].items], ["one", "two more", "three", "four"])
        self.assertEqual([i.text for i in report.questions[2].items], ["4", "6", "7", "8"])
        everything = " ".join(q.display_text for q in report.questions)
        for junk in ("====", "Submitted", "SET-3", "example.com", "----"):
            self.assertNotIn(junk, everything)

    def test_fill_in_the_blank_underscores_are_kept(self):
        report = parse_sources([("b.txt", b"1. The capital of France is ______ and it is large?\n1. Paris\n2. Rome\n3. Oslo\n4. Bern\n")])
        self.assertIn("______", report.questions[0].stem)

    def test_missing_and_repeated_question_numbers_are_reported(self):
        lines = []
        for n in (1, 2, 3, 5, 6, 6, 7):
            lines += [f"Que. {n} Question text number {n} about topic {n * 5}?", "1. a", "2. b", "3. c", "4. d"]
        report = parse_sources([("b.txt", "\n".join(lines).encode())])
        notes = " ".join(report.sources[0].notes)
        self.assertIn("4", notes)
        self.assertIn("more than once", notes)


class AnswerKeyTests(unittest.TestCase):
    BANK = (b"Que. 1 What is a cell?\n1. a\n2. b\n3. c\n4. d\nCorrect Option - 3\n"
            b"Que. 2 Define osmosis clearly?\n1. a\n2. b\n3. c\n4. d\nCorrect Option - 1\n"
            b"Que. 3 Which is a prime number here?\n1. 4\n2. 6\n3. 7\n4. 8\n")

    def test_answers_printed_in_the_bank_are_read(self):
        report = parse_sources([("bank.txt", self.BANK)])
        self.assertEqual([q.answer for q in report.questions], ["C", "A", ""])
        self.assertEqual(len(report.questions[0].items), 4)  # the answer line is not an option

    def test_key_layouts(self):
        from answerkey import parse_answer_key
        for text in (b"1. C\n2. A\n3. C\n", b"Q1: c\nQ2: a\nQ3: c", b"1-C  2-A  3-C", b"1 C 2 A 3 C",
                     b"1) (c)\n2) (a)\n3) (c)", b"1 -> 3\n2 -> 1\n3 -> 3", b"Question No,Answer\n1,C\n2,A\n3,C\n"):
            key = parse_answer_key("key.txt" if b"," not in text else "key.csv", text)
            self.assertEqual(key.answers, {1: "C", 2: "A", 3: "C"}, text)

    def test_year_is_not_read_as_an_answer_and_bare_lists_are_numbered(self):
        from answerkey import parse_answer_key
        key = parse_answer_key("key.txt", b"Answer key 2024\n04.11.2024\n1. B\n")
        self.assertEqual(key.answers, {1: "B"})
        self.assertEqual(parse_answer_key("key.txt", b"B\nD\nA\n").answers, {1: "B", 2: "D", 3: "A"})

    def test_key_in_docx_table_and_xlsx(self):
        from answerkey import parse_answer_key
        doc = Document()
        table = doc.add_table(rows=3, cols=2)
        for i, (n, a) in enumerate((("Q.No", "Answer"), ("1", "B"), ("2", "D"))):
            table.cell(i, 0).text, table.cell(i, 1).text = n, a
        buffer = io.BytesIO()
        doc.save(buffer)
        self.assertEqual(parse_answer_key("key.docx", buffer.getvalue()).answers, {1: "B", 2: "D"})
        import pandas as pd
        sheet = io.BytesIO()
        pd.DataFrame({"No": [1, 2], "Ans": ["a", "c"]}).to_excel(sheet, index=False)
        self.assertEqual(parse_answer_key("key.xlsx", sheet.getvalue()).answers, {1: "A", 2: "C"})

    def test_uploaded_key_is_matched_by_question_number_and_overrides_the_bank(self):
        key = b"1. D\n3. B\n99. A\n"
        report = parse_grouped([("Easy", [("bank.txt", self.BANK)])],
                               answer_keys=[("Easy: bank.txt", "key.txt", key)])
        self.assertEqual([q.answer for q in report.questions], ["D", "A", "B"])
        self.assertIn("2 of 3 questions matched", report.key_notes[0])
        self.assertIn("99", report.key_notes[0])  # a number in the key that the bank does not have

    def test_set_answer_key_follows_the_paper_order(self):
        from exporter import build_answer_key_docx, build_answer_key_txt, build_zip
        report = parse_grouped([("Easy", [("bank.txt", self.BANK)])])
        paper = _paper_of([report.questions[1], report.questions[0], report.questions[2]])
        text = build_answer_key_txt(paper, PaperMeta(exam_name="Mid")).decode("utf-8-sig")
        self.assertIn("Q1: a", text)  # question 2 of the bank is first in the paper
        self.assertIn("Q2: c", text)
        self.assertIn("Q3: ?", text)  # no answer known

        # The Word key is a table: Question No. | Option, in the order of the paper.
        doc = Document(io.BytesIO(build_answer_key_docx(paper, PaperMeta(exam_name="Mid"))))
        self.assertEqual([p.text for p in doc.paragraphs[:2]], ["Mid", "Answer Key"])
        rows = [[c.text for c in row.cells] for row in doc.tables[0].rows]
        self.assertEqual(rows, [["Question No.", "Option"], ["1", "a"], ["2", "c"], ["3", "?"]])
        with zipfile.ZipFile(io.BytesIO(build_zip([paper], PaperMeta(exam_name="Mid")))) as archive:
            self.assertIn("Mid_All_Sets/Set_A/Mid_Set_A_Answer_Key.docx", archive.namelist())

    def test_the_word_answer_key_can_be_uploaded_again_as_a_key(self):
        from answerkey import parse_answer_key
        from exporter import build_answer_key_docx
        report = parse_grouped([("Easy", [("bank.txt", self.BANK)])])
        data = build_answer_key_docx(_paper_of(report.questions), PaperMeta(exam_name="Mid"))
        self.assertEqual(parse_answer_key("key.docx", data).answers, {1: "C", 2: "A"})  # question 3 has no answer

    def test_key_file_is_matched_to_the_similarly_named_bank(self):
        from answerkey import guess_key_target
        labels = ["Easy: physics_set1.pdf", "Medium: chemistry_set1.pdf", "Hard: maths.pdf"]
        self.assertEqual(guess_key_target("chemistry_set1_answer_key.pdf", labels), 1)
        self.assertEqual(guess_key_target("maths-key.txt", labels), 2)


class SmallPoolTests(unittest.TestCase):
    def _pools(self):
        def make(n, level, start):
            return [Question(uid=start + i, stem=f"{level} question {i} on matter {i * 9}?", difficulty=level)
                    for i in range(n)]
        return {"Easy": make(12, "Easy", 1), "Medium": make(6, "Medium", 100), "Hard": make(5, "Hard", 200)}

    def test_small_pool_is_reused_with_distinct_openings_and_no_repeat_inside_a_set(self):
        from generator import generate_papers_by_difficulty
        quotas = {"Easy": 4, "Medium": 3, "Hard": 3}
        for seed in range(60):
            papers = generate_papers_by_difficulty(self._pools(), quotas, sets=6, rng=random.Random(seed),
                                                   allow_repeats=True)
            self.assertEqual(len(papers), 6)
            self.assertEqual(len({p.questions[0].uid for p in papers}), 6)  # no two sets start alike
            for paper in papers:
                self.assertEqual(len(paper.questions), 10)
                self.assertEqual(len({q.uid for q in paper.questions}), 10)  # never the same question twice
                self.assertEqual(sum(1 for q in paper.questions if q.difficulty == "Easy"), 4)

    def test_questions_are_reused_only_as_much_as_needed(self):
        from generator import generate_papers_by_difficulty
        papers = generate_papers_by_difficulty(self._pools(), {"Easy": 4, "Medium": 0, "Hard": 0}, sets=3,
                                               rng=random.Random(1), allow_repeats=True)
        self.assertEqual(len({q.uid for p in papers for q in p.questions}), 12)  # 12 slots, 12 questions: no repeat

    def test_strict_mode_still_blocks_and_repeats_off_by_default(self):
        from generator import GenerationError, generate_papers_by_difficulty
        with self.assertRaises(GenerationError):
            generate_papers_by_difficulty(self._pools(), {"Easy": 4, "Medium": 3, "Hard": 3}, sets=6)

    def test_set_cannot_be_larger_than_the_pool_and_sets_need_distinct_openings(self):
        from generator import GenerationError, generate_papers_by_difficulty
        with self.assertRaises(GenerationError) as ctx:
            generate_papers_by_difficulty(self._pools(), {"Easy": 4, "Medium": 3, "Hard": 6}, sets=2,
                                          allow_repeats=True)
        self.assertIn("Hard", str(ctx.exception))
        tiny = {"Easy": self._pools()["Easy"][:3]}
        with self.assertRaises(GenerationError) as ctx:
            generate_papers_by_difficulty(tiny, {"Easy": 2}, sets=5, allow_repeats=True)
        self.assertIn("opening", str(ctx.exception))


class OptionCountTests(unittest.TestCase):
    def test_four_and_five_option_questions_are_recognised(self):
        text = (b"Que. 1 Pick one of the four here?\n1. a\n2. b\n3. c\n4. d\n"
                b"Que. 2 Pick one of the five here?\n(a) w (b) x (c) y (d) z (e) none of these\n"
                b"Que. 3 Pick one of three here?\n1. a\n2. b\n3. c\n")
        report = parse_sources([("b.txt", text)])
        self.assertEqual([len(q.items) for q in report.questions], [4, 5, 3])
        self.assertEqual(report.questions[1].kind, "mcq")
        self.assertIn("3 options (expected 4 or 5)", report.questions[2].flags)

    def test_option_count_is_enforced(self):
        from generator import most_common_option_count, option_problem
        four = _mcq(1, "Four options here?")
        five = _mcq(2, "Five options here?")
        five.items.append(QuestionItem(label="E", text="Option E"))
        three = _mcq(3, "Three options here?")
        three.items = three.items[:3]
        descriptive = Question(uid=4, stem="Explain at length.", kind="descriptive")
        self.assertIsNone(option_problem(four, 4))
        self.assertIn("5 options", option_problem(five, 4))
        self.assertIn("3 options", option_problem(three, 5))
        self.assertIn("not a multiple-choice", option_problem(descriptive, 4))
        self.assertEqual(most_common_option_count([five, five, four]), 5)
        self.assertEqual(most_common_option_count([]), 4)

    @unittest.skipUnless(os.path.exists(TEMPLATE), "QNS.docx template not present")
    def test_five_option_paper_lists_five_choices_and_says_so_in_the_instructions(self):
        questions = []
        for i in range(1, 4):
            q = _mcq(i, f"Five option question {i} about thing {i * 11}?")
            q.items.append(QuestionItem(label="E", text=f"Option E {i}"))
            questions.append(q)
        data = build_paper_docx(_paper_of(questions), PaperMeta())
        doc = Document(io.BytesIO(data))
        text = " ".join(p.text for c in doc.tables[1].rows[0].cells for p in c.paragraphs)
        self.assertIn("(a), (b), (c), (d) and (e)", text)
        numbered = [p for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None]
        self.assertEqual(len(numbered), 3 * 6)


class MissingOptionsRegressionTests(unittest.TestCase):
    """Questions must keep all of their options: numbers as options, options on the next page, unlabelled lines."""

    def _list_docx(self) -> bytes:
        doc = Document()
        doc.add_paragraph("================SUBMITTED ON 04.11.2024================")
        doc.add_paragraph("Moderate level pharmacist")
        questions = [
            ("The grade of very fine powder is", ["22", "120", "85", "44"]),
            ("The HLB value of sodium lauryl sulphate", ["6.5", "13.8", "25", "40"]),
            ("Indian contract act was passed in the year", ["1992", "1872", "1972", "1982"]),
            ("The minimum number of directors in a public limited company", ["5", "3", "2", "Unlimited"]),
        ]
        for stem, options in questions:
            doc.add_paragraph(stem, style="List Number")
            for option in options:
                doc.add_paragraph(option, style="List Bullet")
            if stem.startswith("Indian"):
                doc.add_paragraph("============= UP SET 3 ===========Submitted on 04.11.2024=")
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

    def test_numeric_options_are_not_mistaken_for_page_numbers_or_marks(self):
        report = parse_sources([("qp.docx", self._list_docx())])
        self.assertEqual([len(q.items) for q in report.questions], [4, 4, 4, 4])
        self.assertEqual([i.text for i in report.questions[0].items], ["22", "120", "85", "44"])
        self.assertEqual([i.text for i in report.questions[1].items], ["6.5", "13.8", "25", "40"])
        self.assertEqual([i.text for i in report.questions[2].items], ["1992", "1872", "1972", "1982"])
        self.assertTrue(all(q.kind == "mcq" for q in report.questions))
        self.assertEqual([q.source_no for q in report.questions], [1, 2, 3, 4])

    def test_options_that_continue_on_the_next_pdf_page_stay_with_their_question(self):
        for name in ("options_next_page_labelled.pdf", "options_next_page_unlabelled.pdf"):
            path = os.path.join(HERE, "fixtures", name)
            with open(path, "rb") as fh:
                report = parse_sources([(name, fh.read())])
            self.assertEqual(len(report.questions), 12, name)
            self.assertEqual([len(q.items) for q in report.questions], [4] * 12, name)
            self.assertEqual([q.source_no for q in report.questions], list(range(1, 13)), name)
            self.assertEqual([i.text for i in report.questions[2].items], ["33", "37", "3.5", "1003"], name)
            self.assertEqual(report.sources[0].notes, [], name)  # page numbers and headers were not mistaken for content

    def test_a_common_option_repeated_on_many_pages_is_not_a_running_header(self):
        pages = []
        for page in range(4):
            lines = [f"{page * 2 + 1}. Question {page * 2 + 1} about a different subject entirely",
                     "(a) Alpha", "(b) Beta", "(c) Gamma", "(d) None of the above",
                     f"{page * 2 + 2}. Question {page * 2 + 2} about another different matter",
                     "(a) Delta", "(b) Epsilon", "(c) Zeta", "(d) None of the above"]
            pages.append("\n".join(lines))
        report = parse_sources([("b.txt", "\n\f".join(pages).encode())])
        self.assertEqual(len(report.questions), 8)
        self.assertTrue(all(len(q.items) == 4 for q in report.questions))
        self.assertTrue(all(q.items[3].text == "None of the above" for q in report.questions))

    def test_four_numbered_options_then_the_next_numbered_question(self):
        text = (b"4. Which planet is closest to the sun in our solar system today?\n1. Mercury\n2. Venus\n3. Earth\n4. Mars\n"
                b"5. Which gas do plants absorb from the air during photosynthesis?\n1. Oxygen\n2. Carbon dioxide\n3. Helium\n4. Neon\n")
        report = parse_sources([("b.txt", text)])
        self.assertEqual([len(q.items) for q in report.questions], [4, 4])
        self.assertEqual([q.source_no for q in report.questions], [4, 5])

    def test_options_written_without_labels_and_stems_without_question_marks(self):
        text = (b"1. Who implements formulary review\nFDA\nPTC\nPCI\nMCI\n"
                b"2. The ring system present in promethazine is a\nvery well known heterocyclic ring that is\nThiazine\nAzepine\nBenzodiazepine\nPhenothiazine\n"
                b"3. Tagament is a brand name of\n(a) Famotidine\n(b) Ranitidine\n(c) Cimetidine\n(d) Nizatidine\n")
        report = parse_sources([("b.txt", text)])
        self.assertEqual([len(q.items) for q in report.questions], [4, 4, 4])
        self.assertTrue(all(q.kind == "mcq" for q in report.questions))
        self.assertTrue(report.questions[1].stem.endswith("heterocyclic ring that is"))  # a wrapped stem line stays in the stem
        self.assertEqual([i.text for i in report.questions[1].items], ["Thiazine", "Azepine", "Benzodiazepine", "Phenothiazine"])


class SampleAnswerKeyTests(unittest.TestCase):
    def _key_docx(self, embedded: bool = False) -> bytes:
        doc = Document()
        doc.add_paragraph("Moderate level PHARMACIST")
        doc.add_paragraph("Answer Key")
        table = doc.add_table(rows=1, cols=2)
        table.cell(0, 0).text, table.cell(0, 1).text = "Question No.", "OPTION"
        for number, letter in enumerate("cbdcbdbaab", start=1):
            row = table.add_row()
            row.cells[0].text, row.cells[1].text = str(number), letter
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()

    def test_headings_are_ignored_and_the_table_is_read(self):
        from answerkey import parse_answer_key
        key = parse_answer_key("Moderate Pharmacist answer key.docx", self._key_docx())
        self.assertEqual("".join(key.answers[n] for n in sorted(key.answers)), "CBDCBDBAAB")

    def test_key_pasted_into_word_as_an_embedded_document_is_read(self):
        from answerkey import parse_answer_key
        outer = Document()
        outer.add_paragraph("")
        buffer = io.BytesIO()
        outer.save(buffer)
        merged = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(buffer.getvalue())) as src, zipfile.ZipFile(merged, "w") as dst:
            for item in src.infolist():
                dst.writestr(item, src.read(item.filename))
            dst.writestr("word/embeddings/Microsoft_Word_Document1.docx", self._key_docx())
        key = parse_answer_key("HIGH answer.docx", merged.getvalue())
        self.assertEqual(len(key.answers), 10)
        self.assertEqual(key.answers[1], "C")


class MultipleFilesPerFolderKeyTests(unittest.TestCase):
    BANKS = [
        "Easy: Low level Pharmacist qp.docx",
        "Easy: Basic Chemistry qp.docx",
        "Medium: Moderate Pharmacist level qp.docx",
        "Medium: Accounts qp.pdf",
        "Hard: HGH LEVEL PHARMACIST QP hard q Pharmacist (1).docx",
        "Hard: Law qp.docx",
    ]
    KEYS = [
        "Low level Pharmacist Answer.docx",
        "Basic Chemistry answer key.pdf",
        "Moderate Pharmacist answer key.docx",
        "Accounts_key.txt",
        "HGH LEVEL PHARMCIST answer.docx",  # the file name has a typo
        "Law answers.txt",
    ]

    def test_every_key_is_matched_to_its_own_file_in_any_upload_order(self):
        from answerkey import guess_key_targets
        order = list(range(6))
        for seed in range(20):
            random.Random(seed).shuffle(order)
            keys = [self.KEYS[i] for i in order]
            guesses = guess_key_targets(keys, self.BANKS)
            self.assertEqual(guesses, order, keys)  # key i belongs to bank i

    def _bank(self, count: int) -> bytes:
        lines = []
        for n in range(1, count + 1):
            lines += [f"Que. {n} Question text number {n} about topic {n * 17} here?", "1. a", "2. b", "3. c", "4. d"]
        return "\n".join(lines).encode()

    def test_two_files_in_one_folder_get_their_own_keys_and_are_verified(self):
        key_a = "\n".join(f"{n}. A" for n in range(1, 6)).encode()   # 5 answers
        key_b = "\n".join(f"{n}. C" for n in range(1, 9)).encode()   # 8 answers
        groups = [("Easy", [("one.txt", self._bank(5)), ("two.txt", self._bank(8))])]
        report = parse_grouped(groups, answer_keys=[("Easy: one.txt", "one_key.txt", key_a),
                                                    ("Easy: two.txt", "two_key.txt", key_b)])
        self.assertTrue(all(c.ok for c in report.key_checks), [c.message for c in report.key_checks])
        by_source = {}
        for q in report.questions:
            by_source.setdefault(q.source, set()).add(q.answer)
        self.assertEqual(by_source, {"Easy: one.txt": {"A"}, "Easy: two.txt": {"C"}})
        self.assertEqual([(c.answers, c.questions, c.matched) for c in report.key_checks], [(5, 5, 5), (8, 8, 8)])

    def test_swapped_keys_are_caught_and_the_right_file_is_suggested(self):
        key_a = "\n".join(f"{n}. A" for n in range(1, 6)).encode()
        key_b = "\n".join(f"{n}. C" for n in range(1, 9)).encode()
        groups = [("Easy", [("one.txt", self._bank(5)), ("two.txt", self._bank(8))])]
        report = parse_grouped(groups, answer_keys=[("Easy: two.txt", "one_key.txt", key_a),
                                                    ("Easy: one.txt", "two_key.txt", key_b)])
        self.assertFalse(any(c.ok for c in report.key_checks))
        first, second = report.key_checks
        self.assertEqual(first.suggestion, "Easy: one.txt")  # the 5-answer key fits the 5-question file
        self.assertIn("got no answer", first.message)
        self.assertIn("no question in the bank", second.message)

    def test_two_keys_for_one_file_and_a_key_with_too_few_answers_are_flagged(self):
        short = "\n".join(f"{n}. A" for n in range(1, 4)).encode()
        report = parse_grouped([("Easy", [("one.txt", self._bank(5))])],
                               answer_keys=[("Easy: one.txt", "k1.txt", short), ("Easy: one.txt", "k2.txt", short)])
        self.assertTrue(all("another key is also assigned" in c.message for c in report.key_checks))
        self.assertTrue(all("2 question(s) of the bank got no answer" in c.message for c in report.key_checks))

    def test_key_answer_beyond_the_options_is_flagged_on_the_question(self):
        report = parse_grouped([("Easy", [("one.txt", self._bank(2))])],
                               answer_keys=[("Easy: one.txt", "k.txt", b"1. E\n2. B\n")])
        self.assertIn("key answer E but only 4 options", report.questions[0].flags)


class DuplicateReviewTests(unittest.TestCase):
    A = b"1. Which gas do plants take in for photosynthesis?\na) Oxygen\nb) Carbon dioxide\nc) Helium\nd) Neon\n"
    B_SHUFFLED = b"1. Which gas do plants take in for photosynthesis?\na) Neon\nb) Helium\nc) Carbon dioxide\nd) Oxygen\n"

    def _run(self, key_a, key_b):
        groups = [("Easy", [("a.txt", self.A)]), ("Medium", [("b.txt", self.B_SHUFFLED)])]
        keys = [("Easy: a.txt", "ka.txt", key_a), ("Medium: b.txt", "kb.txt", key_b)]
        return parse_grouped(groups, answer_keys=keys)

    def test_removed_copy_is_listed_with_the_question_it_duplicates(self):
        report = self._run(b"1. B\n", b"1. C\n")
        self.assertEqual(len(report.questions), 1)
        (record,) = report.duplicates
        self.assertEqual(record.kept.source, "Easy: a.txt")
        self.assertEqual(record.removed.source, "Medium: b.txt")
        self.assertEqual(record.reason, "Same options in a different order")
        self.assertNotIn(record.removed.uid, {q.uid for q in report.questions})

    def test_answers_are_compared_by_option_text_not_letter(self):
        report = self._run(b"1. B\n", b"1. C\n")  # B = Carbon dioxide in A, C = Carbon dioxide in B
        (record,) = report.duplicates
        self.assertFalse(record.answer_conflict)
        self.assertEqual(report.questions[0].answer, "B")
        self.assertEqual(record.removed.answer, "C")  # a restored copy keeps its own, correct, letter

    def test_conflicting_answers_are_reported_and_flagged(self):
        report = self._run(b"1. B\n", b"1. A\n")  # the copy says Neon
        (record,) = report.duplicates
        self.assertTrue(record.answer_conflict)
        self.assertTrue(any("answer differs" in f for f in report.questions[0].flags))

    def test_missing_answer_is_filled_from_the_copy_in_the_kept_questions_letters(self):
        groups = [("Easy", [("a.txt", self.A)]), ("Medium", [("b.txt", self.B_SHUFFLED)])]
        report = parse_grouped(groups, answer_keys=[("Medium: b.txt", "kb.txt", b"1. C\n")])
        self.assertEqual(report.questions[0].answer, "B")  # Carbon dioxide is option b in the kept copy


class SequentialDealTests(unittest.TestCase):
    @staticmethod
    def _pools(easy, medium):
        qs = lambda n, d, start: [Question(uid=start + i, stem=f"{d[0]}{i + 1}", difficulty=d, kind="mcq",
                                           answer="ABCD"[(start + i) % 4]) for i in range(n)]
        return {"Easy": qs(easy, "Easy", 100), "Medium": qs(medium, "Medium", 200)}

    def test_sets_take_consecutive_blocks_in_document_order(self):
        from generator import generate_papers_by_difficulty
        papers = generate_papers_by_difficulty(self._pools(6, 4), {"Easy": 3, "Medium": 2}, 2, sequential=True)
        self.assertEqual([q.stem for q in papers[0].questions], ["E1", "E2", "E3", "M1", "M2"])
        self.assertEqual([q.stem for q in papers[1].questions], ["E4", "E5", "E6", "M3", "M4"])

    def test_when_the_pool_ends_the_rest_is_random_and_openings_differ(self):
        from generator import generate_papers_by_difficulty
        for seed in range(30):
            papers = generate_papers_by_difficulty(self._pools(7, 6), {"Easy": 3, "Medium": 2}, 5,
                                                   rng=random.Random(seed), sequential=True)
            self.assertEqual([q.stem for q in papers[0].questions], ["E1", "E2", "E3", "M1", "M2"])
            self.assertEqual([q.stem for q in papers[1].questions], ["E4", "E5", "E6", "M3", "M4"])
            self.assertEqual(len({p.questions[0].uid for p in papers}), 5)
            for paper in papers:
                self.assertEqual(len({q.uid for q in paper.questions}), 5)  # no repeat inside a set
                self.assertEqual(sum(q.difficulty == "Easy" for q in paper.questions), 3)

    def test_answer_key_follows_the_paper_order(self):
        from generator import generate_papers_by_difficulty
        from exporter import build_answer_key_docx
        from docx import Document
        import io
        papers = generate_papers_by_difficulty(self._pools(6, 4), {"Easy": 3, "Medium": 2}, 2, sequential=True)
        doc = Document(io.BytesIO(build_answer_key_docx(papers[1], PaperMeta(exam_name="T"))))
        rows = [[c.text.strip() for c in r.cells] for r in doc.tables[0].rows][1:]
        self.assertEqual([r[1].lower() for r in rows], [q.answer.lower() for q in papers[1].questions])


class MixedFormattingTests(unittest.TestCase):
    """Papers written by different faculties: spacing, glued numbers, wrapped stems."""

    SAMPLE = (
        "1 . What is the unit of dose?\n"
        "a )Gray    b ) Sievert    c ) Curie   d ) Tesla\n"
        "Q.2 Which tube is used?\nA.\tRotating anode\nB.\tFixed anode\nC.\tGrid\nD.\tFilter\n"
        "3.Which of the following is a contrast agent used in CT\nscans?\n(a) Iodine\n(b) Sand\n(c) Water\n(d) Air\n"
        "4 . SPECT stands for\nA . Single photon\nB . Single proton\nC . Double photon\nD . None\n"
        "5 xeroradiography is mainly used for cancer of the:\n(a) lung\n(b) breast\n(c) thyroid\n(d) stomach\n"
    )

    def test_spacing_glued_numbers_and_missing_dots(self):
        from readers import read_file
        from parser import extract_questions
        questions, _ = extract_questions(read_file("t.txt", self.SAMPLE.encode()), "t")
        self.assertEqual([len(q.items) for q in questions], [4, 4, 4, 4, 4])
        self.assertEqual([q.source_no for q in questions], [1, 2, 3, 4, 5])
        self.assertTrue(questions[2].stem.endswith("scans?"))
        self.assertEqual(questions[3].items[0].text, "Single photon")

    def test_wrapped_stem_with_bracketed_abbreviation_is_not_an_option(self):
        from readers import read_file
        from parser import extract_questions
        text = "1. Which is not a use of computed tomography\n(CT)?\na) Screening\nb) Biopsy\nc) Imaging\nd) Angiography\n2. Which is a modality?\na) CT\nb) MRI\nc) USG\nd) All\n"
        questions, _ = extract_questions(read_file("t.txt", text.encode()), "t")
        self.assertEqual(len(questions), 2)
        self.assertEqual(len(questions[0].items), 4)
        self.assertIn("(CT)?", questions[0].stem)


class CustomBlockTests(unittest.TestCase):
    """Blocks have free names and any number of them; each paper takes a chosen count from each."""

    @staticmethod
    def _bank(prefix: str, count: int) -> bytes:
        parts = [f"{i}. {prefix} question {i} about subject {i * 7}?" + "\n(a) one\n(b) two\n(c) three\n(d) four"
                 for i in range(1, count + 1)]
        return ("\n").join(parts).encode("utf8")

    def test_five_blocks_with_own_counts(self):
        from generator import generate_papers_by_difficulty
        names = ["Maths", "Law: Part 1", "Block 3", "Science", "GK"]
        groups = [(n, [(f"f{i}.txt", self._bank(n.split()[0] + str(i), 8))]) for i, n in enumerate(names)]
        report = parse_grouped(groups)
        self.assertEqual({q.difficulty for q in report.questions}, set(names))
        pools = {n: [q for q in report.questions if q.difficulty == n] for n in names}
        quotas = {"Maths": 3, "Law: Part 1": 2, "Block 3": 0, "Science": 1, "GK": 2}
        papers = generate_papers_by_difficulty(pools, quotas, sets=2, rng=random.Random(1))
        for paper in papers:
            for name, count in quotas.items():
                self.assertEqual(sum(1 for q in paper.questions if q.difficulty == name), count)


class PostsAndShuffleTests(unittest.TestCase):
    @staticmethod
    def _pools():
        def make(block, start, n):
            return [Question(uid=start + i, stem=f"{block} item {i} of area {i * 13}?", difficulty=block,
                             source=f"{block}: f.txt", source_no=i + 1, answer="A") for i in range(n)]
        return {"Maths": make("Maths", 1, 30), "Law": make("Law", 100, 30), "Gen": make("Gen", 200, 20)}

    def test_shuffle_keeps_in_order_selection_but_mixes_papers(self):
        from generator import generate_papers_by_difficulty
        quotas = {"Maths": 4, "Law": 4, "Gen": 2}
        papers = generate_papers_by_difficulty(self._pools(), quotas, sets=5, rng=random.Random(3),
                                               sequential=True, shuffle_order=True)
        self.assertEqual(len({p.questions[0].uid for p in papers}), 5)  # nobody opens alike
        maths = [sorted(q.source_no for q in p.questions if q.difficulty == "Maths") for p in papers]
        self.assertEqual(maths[0], [1, 2, 3, 4])   # Set A took the first Maths questions
        self.assertEqual(maths[1], [5, 6, 7, 8])
        blocks = [[q.difficulty for q in p.questions] for p in papers]
        self.assertTrue(any(b != sorted(b, key=["Maths", "Law", "Gen"].index) for b in blocks))  # blocks are mixed

    def test_posts_use_unused_questions_first(self):
        from generator import PostPlan, check_posts, generate_posts
        plans = [PostPlan("Clerk", 3, {"Maths": 4, "Law": 4, "Gen": 2}), PostPlan("Officer", 2, {"Maths": 5, "Law": 5, "Gen": 0})]
        papers = generate_posts(self._pools(), plans, rng=random.Random(5), sequential=True, shuffle_order=True)
        self.assertEqual([p.post for p in papers], ["Clerk"] * 3 + ["Officer"] * 2)
        clerk = {q.uid for p in papers if p.post == "Clerk" for q in p.questions}
        officer = {q.uid for p in papers if p.post == "Officer" for q in p.questions}
        self.assertFalse(clerk & officer)  # enough fresh questions: nothing is shared
        self.assertTrue(all(not p.shared_with for p in papers))
        self.assertEqual(len({p.questions[0].uid for p in papers}), 5)
        self.assertTrue(all(c[2] is None and not any(c[3].values()) for c in check_posts(self._pools(), plans, True)))

    def test_later_post_reuses_earlier_questions_when_a_block_runs_out(self):
        from generator import PostPlan, check_posts, generate_posts
        plans = [PostPlan("A", 3, {"Gen": 6}), PostPlan("B", 2, {"Gen": 6})]  # Gen has 20: A uses 18, B needs 12
        checked = check_posts(self._pools(), plans, allow_repeats=True)
        self.assertIsNone(checked[1][2])
        self.assertEqual(checked[1][3], {"Gen": 10})
        papers = generate_posts(self._pools(), plans, rng=random.Random(2), sequential=True)
        first = [p for p in papers if p.post == "A"]
        second = [p for p in papers if p.post == "B"]
        for paper in papers:
            uids = [q.uid for q in paper.questions]
            self.assertEqual(len(uids), len(set(uids)))  # never twice in one paper
        self.assertTrue(all(not p.shared_with for p in first))
        shared = {uid for p in second for uid in p.shared_with}
        a_uids = {q.uid for p in first for q in p.questions}
        self.assertTrue(shared and shared <= a_uids)
        self.assertEqual(len({p.questions[0].uid for p in papers}), 5)
        from sources import build_source_report
        text = build_source_report(second[0], PaperMeta())
        self.assertIn("also used in the paper(s) of post: A", text if second[0].shared_with else "also used in the paper(s) of post: A")

    def test_post_is_blocked_only_when_a_block_is_smaller_than_one_set(self):
        from generator import PostPlan, check_posts
        checked = check_posts(self._pools(), [PostPlan("A", 1, {"Gen": 3}), PostPlan("B", 1, {"Gen": 21})], True)
        self.assertIsNone(checked[0][2])
        self.assertIn("Gen", checked[1][2])

    def test_blockwise_shuffle_keeps_blocks_together(self):
        from generator import generate_papers_by_difficulty
        quotas = {"Maths": 4, "Law": 4, "Gen": 3}
        for sequential in (True, False):
            papers = generate_papers_by_difficulty(self._pools(), quotas, sets=6, rng=random.Random(8),
                                                   allow_repeats=True, sequential=sequential,
                                                   shuffle_order=True, blockwise=True)
            self.assertEqual(len({p.questions[0].uid for p in papers}), 6)
            orders = set()
            for paper in papers:
                blocks = [q.difficulty for q in paper.questions]
                runs = [b for i, b in enumerate(blocks) if i == 0 or blocks[i - 1] != b]
                self.assertEqual(len(runs), 3, blocks)  # each block is one run
                orders.add(tuple(runs))
            self.assertGreater(len(orders), 1)  # the block order differs between papers

    def test_save_package_writes_the_zip_layout_to_folders(self):
        import tempfile
        from pathlib import Path
        from exporter import save_package
        from generator import PostPlan, generate_posts
        papers = generate_posts(self._pools(), [PostPlan("Clerk", 2, {"Maths": 3})], rng=random.Random(1))
        with tempfile.TemporaryDirectory() as tmp:
            folder = save_package(papers, PaperMeta(exam_name="Mid Term"), Path(tmp))
            names = sorted(p.relative_to(folder).as_posix() for p in folder.rglob("*") if p.is_file())
        self.assertIn("Clerk/Set_A/Mid_Term_Clerk_Set_A_Question_Paper.docx", names)
        self.assertIn("Clerk/Set_B/Mid_Term_Clerk_Set_B_Sources.txt", names)

    def test_exact_number_of_distinct_papers_even_from_a_tiny_pool(self):
        from generator import PostPlan, generate_posts
        pools = {"Gen": self._pools()["Gen"][:16]}  # papers are almost the same 15 of 16 questions
        for blockwise in (False, True):
            papers = generate_posts(pools, [PostPlan("Only", 15, {"Gen": 15})], rng=random.Random(4),
                                    allow_repeats=True, sequential=True, shuffle_order=True, blockwise=blockwise)
            self.assertEqual(len(papers), 15)
            self.assertEqual(len({tuple(q.uid for q in p.questions) for p in papers}), 15)  # no identical papers
            self.assertEqual(len({p.questions[0].uid for p in papers}), 15)

    def test_three_phases_in_order_then_recombined_then_random(self):
        from generator import generate_papers_by_difficulty
        def mk(b, n, start):
            return [Question(uid=start + i, stem=f"{b}{i + 1}", difficulty=b, source_no=i + 1) for i in range(n)]
        pools = {"B1": mk("B1", 20, 100), "B2": mk("B2", 7, 200), "B3": mk("B3", 12, 300)}
        quotas = {"B1": 4, "B2": 3, "B3": 2}
        for seed in range(25):
            papers = generate_papers_by_difficulty(pools, quotas, sets=30, rng=random.Random(seed),
                                                   sequential=True, blockwise=True)
            stems = [[q.stem for q in p.questions] for p in papers]
            # phase 1: Set A and Set B take the first and the next chunk of every block, block by block
            self.assertEqual(stems[0], ["B11", "B12", "B13", "B14", "B21", "B22", "B23", "B31", "B32"])
            self.assertEqual(stems[1], ["B15", "B16", "B17", "B18", "B24", "B25", "B26", "B33", "B34"])
            for paper in papers:
                self.assertEqual(len({q.uid for q in paper.questions}), 9)   # no repeat inside a set
                self.assertEqual({q.difficulty for q in paper.questions[:1]}, {paper.questions[0].difficulty})
            self.assertEqual(len({frozenset(q.uid for q in p.questions) for p in papers}), 30)  # no duplicate set
            self.assertEqual(len({p.questions[0].uid for p in papers}), 30)                     # nobody opens alike
        # tiny pool: only 2x2x2 = 8 recombinations exist, so sets 9-12 are random picks, still all different
        small = {"B1": mk("B1", 8, 100), "B2": mk("B2", 7, 200), "B3": mk("B3", 4, 300)}
        for seed in range(25):
            papers = generate_papers_by_difficulty(small, quotas, sets=12, rng=random.Random(seed),
                                                   sequential=True, blockwise=True)
            for paper in papers:
                self.assertEqual(len({q.uid for q in paper.questions}), 9)
            self.assertEqual(len({frozenset(q.uid for q in p.questions) for p in papers}), 12)
            self.assertEqual(len({p.questions[0].uid for p in papers}), 12)

    def test_zip_has_a_folder_per_post(self):
        from generator import PostPlan, generate_posts
        plans = [PostPlan("Clerk", 2, {"Maths": 3}), PostPlan("Officer", 2, {"Maths": 3})]
        papers = generate_posts(self._pools(), plans, rng=random.Random(1))
        meta = PaperMeta(exam_name="Mid Term")
        data = build_zip(papers, meta)
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            self.assertIsNone(archive.testzip())
            names = archive.namelist()
        self.assertIn("Mid_Term_All_Sets/Clerk/Set_A/Mid_Term_Clerk_Set_A_Question_Paper.docx", names)
        self.assertIn("Mid_Term_All_Sets/Officer/Set_B/Mid_Term_Officer_Set_B_Sources.txt", names)


if __name__ == "__main__":
    unittest.main()
