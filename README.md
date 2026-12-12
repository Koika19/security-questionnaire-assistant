# security-questionnaire-assistant
Drafts answers to security questionnaires from company documents, with a source for each answer.

## Описание

Прототип ищет подтверждения в локальных документах и заполняет пустые ответы
в Excel. Для каждой найденной цитаты указывает файл и строку либо страницу.
Слабые и неоднозначные совпадения остаются на ручную проверку.

### Запуск

Нужен Python 3.10 или новее.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python questionnaire.py questionnaire.xlsx demo заполненная-анкета.xlsx
```

В первой строке книги Excel нужны столбцы `Question`, `Answer` и `Source`.
В каталоге источников поддерживаются UTF-8-файлы `.md`, `.txt` и PDF с
текстовым слоем. Для PDF в источнике указывается страница, например
`security-policy.pdf:page 2`. Повреждённые или защищённые паролем PDF
пропускаются с сообщением в терминале; сканированные PDF без текстового
слоя не обрабатываются.

Проверки можно запустить командой `python -m unittest discover -s tests`.

Проверьте черновые ответы по исходным документам перед использованием.
Вопросы с разными терминами или требующие объединить несколько фрагментов
могут нуждаться в ручной обработке.

## Local prototype

The prototype searches paragraphs in local Markdown and plain-text documents,
and pages in text-based PDFs.
It copies a matching passage into the answer cell and adds the source file
and line numbers. Questions with weak or competing matches stay blank and
are listed for manual review. Existing answers and source cells are preserved.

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
python questionnaire.py questionnaire.xlsx demo filled.xlsx
```

Open `filled.xlsx`. Row 2 contains the policy excerpt and its source
(`access-policy.md:3`). Row 3 stays blank and is listed in the terminal.
Supply `--sheet 'Sheet name'` to select a worksheet explicitly.

To use your own documents, replace `demo` in the command with a folder of
UTF-8 `.md` and `.txt` files or text-based `.pdf` files. Subfolders are
searched automatically. Separate paragraphs with blank lines so each excerpt
retains its context. PDF sources include the page number, for example
`security-policy.pdf:page 2`.

Search runs locally and matches words shared by the question and a document
paragraph. Review drafts in context before using them. Questions that use
different terms or require combining several passages may need manual work.
Corrupt or password-protected PDFs are skipped with a reason printed in the
terminal. Scanned PDFs without a text layer are not searchable.

Run the automated checks with `python -m unittest discover -s tests`.
