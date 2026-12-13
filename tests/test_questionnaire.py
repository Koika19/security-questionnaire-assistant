"""Регрессионные тесты текущего сценария заполнения анкеты.

Проверяются точное совпадение вопроса, сохранение уже заполненных ячеек и
листов Excel, а также то, что неизвестный вопрос остаётся пустым.
"""

import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook, load_workbook

import questionnaire


QUESTION = "Is multi-factor authentication required for production administrators?"
EXCERPT = "Production administrators must use multi-factor authentication."
SOURCE = "access-policy.md"
HEADERS = ["Question", "Answer", "Source"]


class FillQuestionnaireTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.root = Path(self.temp_dir.name)

        (self.root / SOURCE).write_text(
            f"# Access policy\n\n{EXCERPT}\n", encoding="utf-8"
        )
        self.index_path = self.root / "answers.json"
        self.index_path.write_text(
            json.dumps(
                [{"question": QUESTION, "source": SOURCE, "excerpt": EXCERPT}],
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

    def save_workbook(self, workbook, name="input.xlsx"):
        path = self.root / name
        workbook.save(path)
        return path

    def test_exact_question_match_fills_answer_and_source(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Questionnaire"
        sheet.append(HEADERS)
        sheet.append([QUESTION, None, None])
        input_path = self.save_workbook(workbook)

        output_path = self.root / "filled.xlsx"
        filled, review_rows = questionnaire.fill_questionnaire(
            input_path, self.index_path, output_path
        )

        self.assertEqual(filled, 1)
        self.assertEqual(review_rows, [])

        result = load_workbook(output_path)["Questionnaire"]
        self.assertEqual(result["B2"].value, EXCERPT)
        self.assertEqual(result["C2"].value, SOURCE)

        # Исходная книга используется только как шаблон и не изменяется.
        source_workbook = load_workbook(input_path)["Questionnaire"]
        self.assertIsNone(source_workbook["B2"].value)
        self.assertIsNone(source_workbook["C2"].value)

    def test_existing_answers_and_sheets_are_preserved(self):
        workbook = Workbook()
        cover = workbook.active
        cover.title = "Cover"
        cover["A1"] = "Keep this sheet"

        sheet = workbook.create_sheet("Questionnaire")
        sheet.append(HEADERS)
        sheet.append([QUESTION, None, None])
        sheet.append(["Already answered?", "Existing answer", "manual.pdf"])

        notes = workbook.create_sheet("Notes")
        notes["A1"] = "Keep notes"
        notes["B2"] = 42
        input_path = self.save_workbook(workbook)

        output_path = self.root / "filled.xlsx"
        filled, review_rows = questionnaire.fill_questionnaire(
            input_path, self.index_path, output_path, sheet_name="Questionnaire"
        )

        self.assertEqual(filled, 1)
        self.assertEqual(review_rows, [])

        result = load_workbook(output_path)
        self.assertEqual(result.sheetnames, ["Cover", "Questionnaire", "Notes"])
        self.assertEqual(result["Cover"]["A1"].value, "Keep this sheet")

        result_sheet = result["Questionnaire"]
        self.assertEqual(result_sheet["B2"].value, EXCERPT)
        self.assertEqual(result_sheet["C2"].value, SOURCE)
        self.assertEqual(result_sheet["B3"].value, "Existing answer")
        self.assertEqual(result_sheet["C3"].value, "manual.pdf")

        self.assertEqual(result["Notes"]["A1"].value, "Keep notes")
        self.assertEqual(result["Notes"]["B2"].value, 42)

    def write_index(self, index_path, entries):
        index_path.write_text(
            json.dumps(entries, ensure_ascii=False), encoding="utf-8"
        )
        return index_path

    def test_relative_parent_source_is_rejected(self):
        # Источник с "../" не должен выходить за пределы каталога индекса.
        index_dir = self.root / "index"
        index_dir.mkdir()
        outside_path = self.root / "outside.md"
        outside_path.write_text(EXCERPT, encoding="utf-8")
        index_path = self.write_index(
            index_dir / "answers.json",
            [{"question": QUESTION, "source": "../outside.md", "excerpt": EXCERPT}],
        )

        with self.assertRaisesRegex(ValueError, "inside the index directory"):
            questionnaire.approved_answers(index_path)

    def test_absolute_source_is_rejected(self):
        # Абсолютный путь за пределами каталога индекса запрещён.
        index_dir = self.root / "index"
        index_dir.mkdir()
        outside_path = self.root / "outside.md"
        outside_path.write_text(EXCERPT, encoding="utf-8")
        index_path = self.write_index(
            index_dir / "answers.json",
            [
                {
                    "question": QUESTION,
                    "source": str(outside_path.resolve()),
                    "excerpt": EXCERPT,
                }
            ],
        )

        with self.assertRaisesRegex(ValueError, "inside the index directory"):
            questionnaire.approved_answers(index_path)

    def test_nested_source_inside_index_is_allowed(self):
        # Вложенный путь внутри каталога индекса по-прежнему разрешён.
        index_dir = self.root / "index"
        docs_dir = index_dir / "docs"
        docs_dir.mkdir(parents=True)
        (docs_dir / "policy.md").write_text(EXCERPT, encoding="utf-8")
        index_path = self.write_index(
            index_dir / "answers.json",
            [
                {
                    "question": QUESTION,
                    "source": "docs/policy.md",
                    "excerpt": EXCERPT,
                }
            ],
        )

        answers = questionnaire.approved_answers(index_path)

        self.assertEqual(
            answers[questionnaire.normalize(QUESTION)], (EXCERPT, "docs/policy.md")
        )

    def test_unknown_question_stays_empty_and_is_reported(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Questionnaire"
        sheet.append(HEADERS)
        sheet.append(["How often are backups tested?", None, None])
        input_path = self.save_workbook(workbook)

        output_path = self.root / "filled.xlsx"
        filled, review_rows = questionnaire.fill_questionnaire(
            input_path, self.index_path, output_path
        )

        self.assertEqual(filled, 0)
        self.assertEqual(review_rows, [2])

        result = load_workbook(output_path)["Questionnaire"]
        self.assertIsNone(result["B2"].value)
        self.assertIsNone(result["C2"].value)


if __name__ == "__main__":
    unittest.main()
