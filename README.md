# security-questionnaire-assistant
Drafts answers to security questionnaires from company documents, with a source for each answer.

## Local prototype

The prototype fills blank answer cells using approved excerpts from local
documents. It matches questions after ignoring case, spacing and trailing
question marks. Before drafting an answer, it checks that the excerpt occurs
verbatim in the cited document. Unmatched questions stay blank and their row
numbers are printed for review. The original workbook is used as the template.

### Run

Requires Python 3.10+.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

In Excel, create `questionnaire.xlsx` with these headers in row 1 and two
example questions:

| Question | Answer | Source |
| --- | --- | --- |
| Is multi-factor authentication required for production administrators? | | |
| How often are backups tested? | | |

```sh
python questionnaire.py questionnaire.xlsx demo/answers.json filled.xlsx
```

Open `filled.xlsx`. Row 2 contains the quoted policy and source filename.
Row 3 stays blank and is listed in the terminal for manual review. Supply
`--sheet 'Sheet name'` to select a worksheet explicitly.

To use your own documents, create an answer index like `demo/answers.json`.
Each entry contains a question, a source path relative to the index and an
approved excerpt copied from that source. Source paths must stay inside the
index directory: absolute paths and relative paths escaping it via `..` are
rejected. This version supports existing `.xlsx` sheets with the three
required columns and UTF-8 text sources.
