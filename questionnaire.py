"""Fill a security questionnaire by searching local policy documents."""

import argparse
import re
import unicodedata
from dataclasses import dataclass
from itertools import chain
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader


STOP_WORDS = frozenset(
    """
    a an and are as at be by can do does for from has have how in is it of on or
    our that the their this to use using was were what when where which who will
    with would you your please describe provide explain
    в во для до за из и или как какие какой ли на о об от по под при с у
    что это ваш ваша ваши пожалуйста опишите укажите
    """.split()
)
MIN_COVERAGE = 0.7
MIN_SCORE_GAP = 0.12


@dataclass(frozen=True)
class Passage:
    excerpt: str
    source: str
    terms: frozenset[str]


def search_terms(text):
    normalized = unicodedata.normalize("NFKC", text).casefold().replace("ё", "е")
    return frozenset(re.findall(r"[^\W_]+", normalized)) - STOP_WORDS


def document_passages(documents):
    if not documents.is_dir():
        raise ValueError(f"Document folder not found: {documents}")

    passages = []
    for path in sorted(documents.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in {".md", ".txt", ".pdf"}:
            continue
        source = path.relative_to(documents).as_posix()
        if path.suffix.lower() == ".pdf":
            try:
                reader = PdfReader(path)
            except Exception as error:
                raise ValueError(f"Could not read PDF {source}: {error}") from error
            for page_number, page in enumerate(reader.pages, start=1):
                text = page.extract_text()
                if not text or not text.strip():
                    continue
                for excerpt in re.split(r"\n\s*\n", text.strip()):
                    excerpt = excerpt.strip()
                    terms = search_terms(excerpt)
                    if terms and len(excerpt) <= 32767:
                        passages.append(
                            Passage(excerpt, f"{source}:page {page_number}", terms)
                        )
            continue

        lines = path.read_text(encoding="utf-8-sig").splitlines()
        paragraph = []
        for number, line in enumerate(chain(lines, ("",)), start=1):
            if line.strip():
                paragraph.append(line)
                continue
            if paragraph:
                excerpt = "\n".join(paragraph).strip()
                terms = search_terms(excerpt)
                if terms and len(excerpt) <= 32767:
                    first_line = number - len(paragraph)
                    last_line = number - 1
                    location = f"{source}:{first_line}"
                    if last_line != first_line:
                        location += f"-{last_line}"
                    passages.append(Passage(excerpt, location, terms))
                paragraph.clear()

    if not passages:
        raise ValueError(
            "No searchable text found in UTF-8 Markdown, text or text-layer PDF documents."
        )
    return passages


def find_passage(question, passages):
    terms = search_terms(question)
    if len(terms) < 2:
        return None

    scores = {}
    for passage in passages:
        matched = len(terms & passage.terms)
        coverage = matched / len(terms)
        if matched >= 2:
            scores.setdefault(passage.excerpt, (coverage, passage))

    ranked = sorted(scores.values(), key=lambda item: item[0], reverse=True)
    if not ranked or ranked[0][0] < MIN_COVERAGE:
        return None
    if len(ranked) > 1 and ranked[0][0] - ranked[1][0] < MIN_SCORE_GAP:
        return None
    return ranked[0][1]


def fill_questionnaire(input_path, documents, output_path, sheet_name=None):
    if output_path.resolve() == input_path.resolve():
        raise ValueError("Choose a separate output file.")
    if input_path.suffix.lower() != ".xlsx" or output_path.suffix.lower() != ".xlsx":
        raise ValueError("Input and output must use .xlsx.")
    passages = document_passages(documents)
    workbook = load_workbook(input_path)
    sheet = workbook[sheet_name] if sheet_name else workbook.active
    columns = {}
    for cell in sheet[1]:
        if isinstance(cell.value, str):
            header = cell.value.strip().casefold()
            if header in {"question", "answer", "source"}:
                if header in columns:
                    raise ValueError(f"Duplicate column: {header}")
                columns[header] = cell.column
    if len(columns) != 3:
        raise ValueError("Row 1 must contain Question, Answer and Source columns.")

    filled = 0
    review_rows = []
    for row in range(2, sheet.max_row + 1):
        question = sheet.cell(row, columns["question"]).value
        if not isinstance(question, str) or not question.strip():
            continue
        answer_cell = sheet.cell(row, columns["answer"])
        source_cell = sheet.cell(row, columns["source"])
        if answer_cell.value is not None or source_cell.value is not None:
            continue
        match = find_passage(question, passages)
        if match is None:
            review_rows.append(row)
            continue
        answer_cell.value = match.excerpt
        source_cell.value = match.source
        answer_cell.data_type = source_cell.data_type = "s"
        filled += 1
    with output_path.open("xb") as output_file:
        workbook.save(output_file)
    return filled, review_rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument(
        "documents", type=Path, help="Folder of Markdown and text documents."
    )
    parser.add_argument("output", type=Path)
    parser.add_argument("--sheet", help="Worksheet name. Defaults to the active sheet.")
    args = parser.parse_args()
    try:
        filled, review_rows = fill_questionnaire(
            args.input, args.documents, args.output, args.sheet
        )
    except (OSError, KeyError, TypeError, ValueError) as error:
        parser.exit(1, f"Error: {error}\n")
    print(f"Drafted {filled} answers. Rows for manual review: {review_rows}")


if __name__ == "__main__":
    main()
