"""Fill a security questionnaire using approved questions and source excerpts."""

import argparse
import json
from pathlib import Path
import unicodedata

from openpyxl import load_workbook


def normalize(question):
    return " ".join(unicodedata.normalize("NFKC", question).casefold().split()).rstrip("?.")


def approved_answers(index_path):
    entries = json.loads(index_path.read_text(encoding="utf-8"))
    index_dir = index_path.parent.resolve()
    answers = {}
    for entry in entries:
        source = entry["source"]
        excerpt = entry["excerpt"].strip()
        source_path = (index_path.parent / source).resolve()
        # Источники должны находиться внутри каталога индекса: запрещаем
        # абсолютные пути и относительные пути с выходом через "..".
        try:
            source_path.relative_to(index_dir)
        except ValueError:
            raise ValueError(
                f"Source must stay inside the index directory: {source}"
            ) from None
        if not excerpt or excerpt not in source_path.read_text(encoding="utf-8"):
            raise ValueError(f"Excerpt missing from {source}: {entry['question']}")
        key = normalize(entry["question"])
        if not key or key in answers:
            raise ValueError(f"Invalid or duplicate question: {entry['question']}")
        answers[key] = (excerpt, source)
    return answers


def fill_questionnaire(input_path, index_path, output_path, sheet_name=None):
    if output_path.resolve() in {input_path.resolve(), index_path.resolve()}:
        raise ValueError("Choose a separate output file.")
    if input_path.suffix.lower() != ".xlsx" or output_path.suffix.lower() != ".xlsx":
        raise ValueError("Input and output must use .xlsx.")
    answers = approved_answers(index_path)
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
        match = answers.get(normalize(question))
        if match is None:
            review_rows.append(row)
            continue
        answer_cell.value, source_cell.value = match
        answer_cell.data_type = source_cell.data_type = "s"
        filled += 1
    with output_path.open("xb") as output_file:
        workbook.save(output_file)
    return filled, review_rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("index", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--sheet", help="Worksheet name. Defaults to the active sheet.")
    args = parser.parse_args()
    try:
        filled, review_rows = fill_questionnaire(args.input, args.index, args.output, args.sheet)
    except (OSError, KeyError, TypeError, ValueError) as error:
        parser.exit(1, f"Error: {error}\n")
    print(f"Drafted {filled} answers. Rows for manual review: {review_rows}")


if __name__ == "__main__":
    main()
