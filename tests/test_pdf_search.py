import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from questionnaire import fill_questionnaire


class FakePage:
    def __init__(self, text):
        self.text = text

    def extract_text(self):
        return self.text


class PdfSearchTests(unittest.TestCase):
    def test_answer_source_contains_page_number_in_output_workbook(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            documents = root / "documents"
            documents.mkdir()
            (documents / "security-policy.pdf").write_bytes(b"mock PDF")

            input_path = root / "questionnaire.xlsx"
            output_path = root / "filled.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(("Question", "Answer", "Source"))
            sheet.append(
                (
                    "Is multi-factor authentication required for production administrators?",
                    None,
                    None,
                )
            )
            workbook.save(input_path)

            fake_reader = type(
                "FakeReader",
                (),
                {
                    "pages": [
                        FakePage("Unrelated page about office visitors."),
                        FakePage(
                            "Production administrators require multi-factor authentication."
                        ),
                    ]
                },
            )
            with patch("questionnaire.PdfReader", return_value=fake_reader):
                filled, review_rows = fill_questionnaire(
                    input_path, documents, output_path
                )

            result = load_workbook(output_path).active
            self.assertEqual((filled, review_rows), (1, []))
            self.assertEqual(
                result.cell(2, 2).value,
                "Production administrators require multi-factor authentication.",
            )
            self.assertEqual(
                result.cell(2, 3).value, "security-policy.pdf:page 2"
            )


if __name__ == "__main__":
    unittest.main()
