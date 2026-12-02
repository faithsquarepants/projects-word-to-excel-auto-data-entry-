# Project Records Manager

Turns Word documents of EIA / consultancy project records into a clean, structured table (Excel or CSV) **automatically**, so nobody has to copy the data over by hand.

I built the first version during my attachment at the Environmental Management Agency (EMA), where project records lived in Word documents and had to be re-typed into a spreadsheet field by field. The first version only extracted the text and exported an empty template. This version reads the fields itself and tells you which ones it was unsure about.

> The repository contains **no real EMA records**. Everything under `data/` is synthetic and made up for demonstration.

## What it does

- Reads one `.docx` file, or every `.docx` in a folder
- Finds **many projects in one document** and creates one row per project
- Understands several layouts: `Label: value` lines, two-column tables, consultant tables, and registers with one project per table row
- Collects numbered comments, consultants with their qualifications, and conditions into separate columns
- Reads money in **both currencies** (`USD 12,500`, `$12,500`, `ZiG 340 000`, `ZWG 340000`) into numeric USD and ZiG columns
- Reads dates written day-first (`15/01/2026`, `3 February 2026`, `2026-01-15`) into one format
- Writes a **Parse Warnings** column for anything unclear (unreadable date, amount with no currency, missing project number, more comments than columns), so you only check those rows
- Never silently drops data: extra comments/consultants/conditions are merged into the last slot and flagged

## Quick start

```bash
git clone https://github.com/faithsquarepants/project-records-manager.git
cd project-records-manager
pip install -r requirements.txt

# Try it on the synthetic sample document
python project_records.py --input data/sample_projects.docx --output output/records.xlsx

# Your own file, or a whole folder of .docx files
python project_records.py --input data/my_projects.docx
python project_records.py --input data/

# CSV instead of Excel
python project_records.py --input data/my_projects.docx --format csv

# Blank template with all the columns
python project_records.py --output output/template.xlsx
```

No setup needed to try it online: open `notebooks/project_records_colab.ipynb` in Google Colab.

## Example

Input (a Word document):

```
Project Name: Example Solar Farm Phase 1
Project Number: EIA/2025/001
Consultants:
1. Tendai Example (MSc Environmental Science)
Reviewer Comments:
1. Provide a stakeholder consultation report.
Project Cost: USD 12,500 / ZiG 340,000
Date Paid: 15/01/2026
Result: Approved with conditions
```

Output (one row, shortened):

| Project Name | Project Number | Consultant 1 | Qualification 1 | Comment 1 | Project Cost USD | Project Cost ZIG | Date Paid | Result |
|---|---|---|---|---|---|---|---|---|
| Example Solar Farm Phase 1 | EIA/2025/001 | Tendai Example | MSc Environmental Science | Provide a stakeholder consultation report. | 12500 | 340000 | 2026-01-15 | Approved with conditions |

## Output columns (48 + 2)

| Group | Columns |
|---|---|
| Identity | Project Name, Project Number |
| Review comments | Comment 1 to Comment 23 |
| Consultancy | Consultancy |
| Consultants | Consultant 1 to 6, Qualification 1 to 6 |
| Conditions | Condition 1 to 3 |
| Money | Project Cost USD / ZIG, Amount Paid USD / ZIG |
| Payment | Receipt, Date Paid |
| Outcome | Result |
| Added by the tool | Source File, Parse Warnings |

The slot counts are constants at the top of `project_records.py` (`N_COMMENTS`, `N_CONSULTANTS`, `N_CONDITIONS`).

## Using it on your own documents

The parser recognises fields by their label. If your documents say "Name of Development" instead of "Project Name", add the wording to `FIELD_ALIASES` in `project_records.py`:

```python
"name": ["project name", "name of project", "name of development"],
```

Run it, then open the **Parse Warnings** column. Fix the wording or the alias list for anything flagged. See `data/sample_projects.docx` for the layouts that are supported.

## Limitations

- It matches **labels and layouts, not meaning**. A document laid out very differently (for example, details in free-flowing paragraphs) will need new aliases or a new rule.
- A bare number with no currency (`5000`) is assumed to be USD and flagged.
- Dates are read day-first (`03/02/2026` is 3 February).
- Comments inside text boxes, headers/footers and nested tables are not read.
- Tested on the synthetic sample and the unit tests below. Always skim the warnings on a new batch of real documents.

## Project structure

```
project_records.py        parser + CLI
scripts/make_sample_docx.py   rebuilds the synthetic sample document
tests/test_project_records.py unit tests
notebooks/                Colab notebook
data/                     sample_projects.docx (synthetic)
output/                   results (ignored by git)
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```

## Tech

Python, pandas, python-docx, openpyxl.

## License

MIT
