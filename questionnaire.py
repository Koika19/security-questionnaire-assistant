"""Fill a security questionnaire by searching local policy documents."""

import argparse
import re
import sys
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


def concise_error(error):
    detail = str(error).strip() or type(error).__name__
    return f"{type(error).__name__}: {detail[:200]}"


def pdf_passages(path, documents):
    source = path.relative_to(documents).as_posix()
    passages = []
    skipped = []
    has_extractable_text = False
    page_number = 0

    try:
        reader = PdfReader(path)
        try:
            encrypted = reader.is_encrypted
        except AttributeError:
            encrypted = False
        if encrypted:
            try:
                if not reader.decrypt(""):
                    return passages, [(source, "encrypted PDF; password required")]
            except Exception as error:
                return passages, [
                    (source, f"encrypted PDF could not be opened: {concise_error(error)}")
                ]

        try:
            for page_number, page in enumerate(reader.pages, start=1):
                try:
                    text = (page.extract_text() or "").strip()
                except Exception as error:
                    skipped.append(
                        (
                            source,
                            f"page {page_number} could not be extracted: {concise_error(error)}",
                        )
                    )
                    continue

                if not text:
                    continue
                has_extractable_text = True

                for excerpt in re.split(r"\n\s*\n", text):
                    excerpt = excerpt.strip()
                    terms = search_terms(excerpt)
                    if not terms:
                        continue
                    if len(excerpt) > 32767:
                        skipped.append(
                            (source, f"page {page_number} exceeds Excel's cell limit")
                        )
                        continue
                    passages.append(
                        Passage(excerpt, f"{source}:page {page_number}", terms)
                    )
        except Exception as error:
            location = f"page {page_number + 1}" if page_number else "page list"
            skipped.append(
                (source, f"could not read {location}: {concise_error(error)}")
            )
    except Exception as error:
        skipped.append((source, f"could not open PDF: {concise_error(error)}"))

    if not has_extractable_text and not skipped:
        skipped.append((source, "no extractable text; PDF may be scanned or empty"))
    return passages, skipped


def document_passages(documents, skipped_documents=None):
    if not documents.is_dir():
        raise ValueError(f"Document folder not found: {documents}")

    skipped_documents = skipped_documents if skipped_documents is not None else []
    passages = []
    for path in sorted(documents.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in {".md", ".txt", ".pdf"}:
            continue
        source = path.relative_to(documents).as_posix()
        if path.suffix.lower() == ".pdf":
            pdf_items, pdf_skips = pdf_passages(path, documents)
            passages.extend(pdf_items)
            skipped_documents.extend(pdf_skips)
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
        skipped_summary = "; ".join(
            f"{source} ({reason})" for source, reason in skipped_documents
        )
        detail = f" Skipped documents: {skipped_summary}." if skipped_summary else ""
        raise ValueError(
            "No searchable text found in UTF-8 Markdown, text or text-layer PDF documents."
            + detail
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


def fill_questionnaire(
    input_path, documents, output_path, sheet_name=None, skipped_documents=None
):
    if output_path.resolve() == input_path.resolve():
        raise ValueError("Choose a separate output file.")
    if input_path.suffix.lower() != ".xlsx" or output_path.suffix.lower() != ".xlsx":
        raise ValueError("Input and output must use .xlsx.")
    passages = document_passages(documents, skipped_documents)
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
        "documents", type=Path, help="Folder of PDF, Markdown and text documents."
    )
    parser.add_argument("output", type=Path)
    parser.add_argument("--sheet", help="Worksheet name. Defaults to the active sheet.")
    args = parser.parse_args()
    skipped_documents = []
    try:
        filled, review_rows = fill_questionnaire(
            args.input,
            args.documents,
            args.output,
            args.sheet,
            skipped_documents,
        )
    except (OSError, KeyError, TypeError, ValueError) as error:
        for source, reason in skipped_documents:
            print(f"Skipped document {source}: {reason}", file=sys.stderr)
        parser.exit(1, f"Error: {error}\n")
    for source, reason in skipped_documents:
        print(f"Skipped document {source}: {reason}", file=sys.stderr)
    print(f"Drafted {filled} answers. Rows for manual review: {review_rows}")


if __name__ == "__main__":
    main()
