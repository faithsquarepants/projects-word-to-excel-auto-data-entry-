"""
Project Records Manager
=======================
Reads Word documents (.docx) and AUTOMATICALLY fills a structured table of
EIA / consultancy project records, so nothing has to be typed in by hand.

What it understands
-------------------
Labelled lines            Project Name: Mazowe Solar Farm
Two-column tables         | Project Number | EIA/2025/014 |
One-row-per-project tables (header row = field names; one project per row)
Sections with lists       Comments / Consultants / Conditions followed by
                          numbered or bulleted items
Money in two currencies   "USD 5,000", "$5 000", "ZiG 450,000", "ZWG 450000"
Dates (day first)         15/01/2026, 15 January 2026, 2026-01-15

Anything it could not read confidently is written to the "Parse Warnings"
column so you can check just those rows instead of re-typing everything.

Usage
-----
    python project_records.py --input data/projects.docx --output output/records.xlsx
    python project_records.py --input data/            # every .docx in a folder
    python project_records.py --output output/template.xlsx   # blank template
"""

from __future__ import annotations

import argparse
import glob
import os
import re

import pandas as pd
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

# ── Column Definitions ────────────────────────────────────────────────────────

N_COMMENTS = 23
N_CONSULTANTS = 6
N_CONDITIONS = 3

COLUMNS = (
    ["Project Name", "Project Number"]
    + [f"Comment {i}" for i in range(1, N_COMMENTS + 1)]
    + ["Consultancy"]
    + [c for i in range(1, N_CONSULTANTS + 1)
       for c in (f"Consultant {i}", f"Qualification {i}")]
    + [f"Condition {i}" for i in range(1, N_CONDITIONS + 1)]
    + ["Project Cost USD", "Project Cost ZIG",
       "Amount Paid USD", "Amount Paid ZIG",
       "Receipt", "Date Paid", "Result"]
)

EXTRA_COLUMNS = ["Source File", "Parse Warnings"]
OUTPUT_COLUMNS = COLUMNS + EXTRA_COLUMNS


# ── Label Dictionaries ────────────────────────────────────────────────────────
# Keys are "normalised" labels (lower case, punctuation removed). Add your own
# wording here if your documents use different labels.

FIELD_ALIASES = {
    "name": ["project name", "name of project", "project title",
             "title of project", "project"],
    "number": ["project number", "project no", "project ref",
               "project reference", "reference number", "reference no",
               "ref no", "ref", "eia number", "eia no"],
    "consultancy": ["consultancy", "consultancy name", "name of consultancy",
                    "consulting firm", "consultant firm", "firm"],
    "cost": ["project cost", "cost", "total cost", "project value",
             "estimated cost"],
    "cost_usd": ["project cost usd", "cost usd", "total cost usd"],
    "cost_zig": ["project cost zig", "cost zig", "project cost zwg",
                 "cost zwg", "total cost zig"],
    "paid": ["amount paid", "paid", "payment", "fee paid"],
    "paid_usd": ["amount paid usd", "paid usd", "payment usd"],
    "paid_zig": ["amount paid zig", "paid zig", "amount paid zwg",
                 "paid zwg", "payment zig"],
    "receipt": ["receipt", "receipt number", "receipt no", "receipt num"],
    "date_paid": ["date paid", "payment date", "date of payment", "paid on"],
    "result": ["result", "final result", "outcome", "decision",
               "final decision", "status"],
}

SECTION_ALIASES = {
    "comments": ["comments", "reviewer comments", "review comments",
                 "comments from reviewers", "reviewers comments"],
    "consultants": ["consultants", "consultant team",
                    "consultants and qualifications", "team", "consultant"],
    "conditions": ["conditions", "project conditions", "approval conditions",
                   "conditions of approval"],
}

_FIELD_LOOKUP = {a: k for k, names in FIELD_ALIASES.items() for a in names}
_SECTION_LOOKUP = {a: k for k, names in SECTION_ALIASES.items() for a in names}

SINGLE_TEXT_FIELDS = {
    "name": "Project Name", "number": "Project Number",
    "consultancy": "Consultancy", "receipt": "Receipt", "result": "Result",
}


# ── Small Helpers ─────────────────────────────────────────────────────────────

def normalise(label: str) -> str:
    """'Project Cost (USD):' -> 'project cost usd'"""
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", label.lower())).strip()


_LIST_PREFIX = re.compile(r"^\s*(?:\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|[•●▪◦\-–—*])\s+")


def strip_list_marker(text: str) -> str:
    """'3. Provide a waste plan' -> 'Provide a waste plan'"""
    return _LIST_PREFIX.sub("", text).strip()


_NUM = r"(\d[\d,\s]*(?:\.\d+)?)"
_USD_BEFORE = re.compile(r"(?:US\$|USD|\$)\s*" + _NUM, re.I)
_USD_AFTER = re.compile(_NUM + r"\s*(?:USD|US\$)", re.I)
_ZIG_BEFORE = re.compile(r"(?:ZiG|ZWG)\s*\$?\s*" + _NUM, re.I)
_ZIG_AFTER = re.compile(_NUM + r"\s*(?:ZiG|ZWG)", re.I)
_PLAIN_NUMBER = re.compile(r"^\s*" + _NUM + r"\s*$")


def _to_float(text: str) -> float:
    return float(re.sub(r"[,\s]", "", text))


def parse_money(text: str) -> dict:
    """
    Pull USD and ZiG amounts out of free text.

    Returns {'usd': float|None, 'zig': float|None, 'plain': float|None}
    'plain' is a bare number with no currency written next to it.
    """
    out = {"usd": None, "zig": None, "plain": None}
    if not text:
        return out
    for pattern in (_USD_BEFORE, _USD_AFTER):
        m = pattern.search(text)
        if m:
            out["usd"] = _to_float(m.group(1))
            break
    for pattern in (_ZIG_BEFORE, _ZIG_AFTER):
        m = pattern.search(text)
        if m:
            out["zig"] = _to_float(m.group(1))
            break
    if out["usd"] is None and out["zig"] is None:
        m = _PLAIN_NUMBER.match(text)
        if m:
            out["plain"] = _to_float(m.group(1))
    return out


def parse_date(text: str):
    """Return (ISO date string, ok). Day-first, as used in Zimbabwe."""
    text = (text or "").strip()
    if not text:
        return None, True
    if re.match(r"^\d{4}-\d{2}-\d{2}$", text):
        parsed = pd.to_datetime(text, format="%Y-%m-%d", errors="coerce")
    else:
        parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        return text, False
    return parsed.strftime("%Y-%m-%d"), True


_CONSULTANT_PAREN = re.compile(r"^(.*?)\s*\((.+)\)\s*$")
_CONSULTANT_SPLIT = re.compile(r"\s[-–—]\s|,\s*|\s*\|\s*|:\s+")


def parse_consultant(text: str) -> tuple[str, str]:
    """
    'Jane Moyo (MSc Environmental Science)'  -> name, qualification
    'Jane Moyo - MSc Environmental Science'  -> name, qualification
    'Jane Moyo, MSc Environmental Science'   -> name, qualification
    """
    text = strip_list_marker(text)
    m = _CONSULTANT_PAREN.match(text)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    parts = _CONSULTANT_SPLIT.split(text, maxsplit=1)
    if len(parts) == 2:
        return parts[0].strip(), parts[1].strip()
    return text.strip(), ""


# ── Word Document Reader ──────────────────────────────────────────────────────

def extract_text_from_docx(filepath: str) -> list[str]:
    """Extract all paragraph text from a Word document (for quick inspection)."""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")
    doc = Document(filepath)
    paragraphs = [para.text for para in doc.paragraphs]
    print(f"✔  Extracted {len(paragraphs)} paragraphs from '{filepath}'")
    return paragraphs


def display_text(paragraphs: list[str]):
    """Print extracted text to the console."""
    print("\n" + "=" * 60)
    print("EXTRACTED DOCUMENT TEXT")
    print("=" * 60)
    print("\n".join(paragraphs))
    print("=" * 60 + "\n")


def _iter_blocks(doc):
    """Yield paragraphs and tables in the order they appear in the document."""
    for child in doc.element.body.iterchildren():
        if child.tag.endswith("}p"):
            yield Paragraph(child, doc)
        elif child.tag.endswith("}tbl"):
            yield Table(child, doc)


def _table_rows(table: Table) -> list[list[str]]:
    """Table as a list of rows; merged cells are only counted once."""
    rows = []
    for row in table.rows:
        cells, seen = [], set()
        for cell in row.cells:
            if id(cell._tc) in seen:
                continue
            seen.add(id(cell._tc))
            cells.append(cell.text.strip())
        rows.append(cells)
    return rows


# ── Record Builder ────────────────────────────────────────────────────────────

class _Record:
    """One project while it is being assembled."""

    def __init__(self):
        self.fields: dict[str, str] = {}
        self.comments: list[str] = []
        self.consultants: list[tuple[str, str]] = []
        self.conditions: list[str] = []

    def is_empty(self) -> bool:
        return not (self.fields or self.comments or self.consultants or self.conditions)

    def to_row(self, source: str) -> dict:
        warnings: list[str] = []
        row = {c: None for c in OUTPUT_COLUMNS}
        row["Source File"] = source

        for key, column in SINGLE_TEXT_FIELDS.items():
            row[column] = self.fields.get(key) or None

        # Lists (never silently drop overflow: join it into the last slot)
        self._fill_list(row, "Comment {}", self.comments, N_COMMENTS, "comments", warnings)
        self._fill_list(row, "Condition {}", self.conditions, N_CONDITIONS, "conditions", warnings)
        for i, (name, qual) in enumerate(self.consultants[:N_CONSULTANTS], start=1):
            row[f"Consultant {i}"] = name or None
            row[f"Qualification {i}"] = qual or None
        extra = self.consultants[N_CONSULTANTS:]
        if extra:
            last_n, last_q = f"Consultant {N_CONSULTANTS}", f"Qualification {N_CONSULTANTS}"
            row[last_n] = " | ".join([row[last_n] or ""] + [n for n, _ in extra]).strip(" |")
            row[last_q] = " | ".join([row[last_q] or ""] + [q for _, q in extra]).strip(" |")
            warnings.append(f"{len(self.consultants)} consultants found; "
                            f"extras merged into slot {N_CONSULTANTS}")

        # Money
        for prefix, label in (("cost", "Project Cost"), ("paid", "Amount Paid")):
            usd = zig = None
            for key, kind in ((f"{prefix}_usd", "usd"), (f"{prefix}_zig", "zig"), (prefix, "any")):
                value = self.fields.get(key)
                if not value:
                    continue
                m = parse_money(value)
                if m["usd"] is None and m["zig"] is None and m["plain"] is None:
                    warnings.append(f"{label}: could not read an amount from '{value}'")
                    continue
                if kind == "usd":
                    usd = m["usd"] if m["usd"] is not None else m["plain"]
                elif kind == "zig":
                    zig = m["zig"] if m["zig"] is not None else m["plain"]
                else:
                    if m["usd"] is not None:
                        usd = m["usd"]
                    if m["zig"] is not None:
                        zig = m["zig"]
                    if m["plain"] is not None and usd is None and zig is None:
                        usd = m["plain"]
                        warnings.append(f"{label}: no currency written ('{value}'), assumed USD")
            row[f"{label} USD"] = usd
            row[f"{label} ZIG"] = zig

        # Date
        date_text = self.fields.get("date_paid", "")
        iso, ok = parse_date(date_text)
        row["Date Paid"] = iso
        if not ok:
            warnings.append(f"Date Paid: could not read '{date_text}', kept as text")

        # Sanity checks
        if not row["Project Name"]:
            warnings.append("Project Name not found")
        if not row["Project Number"]:
            warnings.append("Project Number not found")
        if not row["Result"]:
            warnings.append("Result not found")

        row["Parse Warnings"] = "; ".join(warnings) if warnings else None
        return row

    @staticmethod
    def _fill_list(row, pattern, items, limit, label, warnings):
        for i, text in enumerate(items[:limit], start=1):
            row[pattern.format(i)] = text
        if len(items) > limit:
            last = pattern.format(limit)
            row[last] = " | ".join([row[last]] + items[limit:])
            warnings.append(f"{len(items)} {label} found; extras merged into the last slot")


class _Parser:
    """Walks a document and builds records."""

    def __init__(self):
        self.records: list[_Record] = []
        self.current = _Record()
        self.section: str | None = None
        self.unmatched = 0

    # -- record control ------------------------------------------------------
    def _new_record(self):
        if not self.current.is_empty():
            self.records.append(self.current)
        self.current = _Record()
        self.section = None

    def finish(self) -> list[_Record]:
        if not self.current.is_empty():
            self.records.append(self.current)
        return self.records

    # -- assigning values ----------------------------------------------------
    def set_field(self, key: str, value: str):
        value = value.strip()
        if not value:
            self.section = None
            return
        # A second project name / number means a new project has started.
        if key in ("name", "number") and key in self.current.fields:
            self._new_record()
        self.current.fields[key] = value
        self.section = None

    def add_item(self, section: str, text: str):
        text = strip_list_marker(text)
        if not text:
            return
        if section == "comments":
            self.current.comments.append(text)
        elif section == "conditions":
            self.current.conditions.append(text)
        elif section == "consultants":
            self.current.consultants.append(parse_consultant(text))

    # -- paragraphs ----------------------------------------------------------
    def feed_paragraph(self, text: str):
        text = text.strip()
        if not text:
            return
        if ":" in text:
            label, _, value = text.partition(":")
            norm = normalise(label)
            if norm in _FIELD_LOOKUP:
                self.set_field(_FIELD_LOOKUP[norm], value)
                return
            if norm in _SECTION_LOOKUP:
                self.section = _SECTION_LOOKUP[norm]
                if value.strip():
                    self.add_item(self.section, value)
                return
        if normalise(text) in _SECTION_LOOKUP:
            self.section = _SECTION_LOOKUP[normalise(text)]
            return
        if self.section:
            self.add_item(self.section, text)
        else:
            self.unmatched += 1

    # -- tables --------------------------------------------------------------
    def feed_table(self, table: Table):
        rows = [r for r in _table_rows(table) if any(r)]
        if not rows:
            return
        header = [normalise(c) for c in rows[0]]

        # Consultant list: Name | Qualification
        if "qualification" in header or "qualifications" in header:
            name_col = next((i for i, h in enumerate(header)
                             if h in ("consultant", "consultants", "name",
                                      "consultant name", "name of consultant")), 0)
            qual_col = next(i for i, h in enumerate(header)
                            if h in ("qualification", "qualifications"))
            for r in rows[1:]:
                if len(r) > max(name_col, qual_col) and r[name_col]:
                    self.current.consultants.append((r[name_col], r[qual_col]))
            return

        # Single-column list tables: Comments / Conditions
        if len(header) == 1 and header[0] in _SECTION_LOOKUP:
            section = _SECTION_LOOKUP[header[0]]
            for r in rows[1:]:
                self.add_item(section, r[0])
            return

        # Register: header cells are field names, one project per row
        if sum(h in _FIELD_LOOKUP for h in header) >= 2 and len(rows) > 1:
            for r in rows[1:]:
                self._new_record()
                for h, value in zip(header, r):
                    if h in _FIELD_LOOKUP:
                        self.set_field(_FIELD_LOOKUP[h], value)
                self._new_record()
            return

        # Two-column key/value table
        for r in rows:
            if len(r) < 2:
                continue
            norm = normalise(r[0])
            value = "\n".join(r[1:]) if len(r) > 2 else r[1]
            if norm in _FIELD_LOOKUP:
                self.set_field(_FIELD_LOOKUP[norm], value)
            elif norm in _SECTION_LOOKUP:
                section = _SECTION_LOOKUP[norm]
                for line in value.splitlines():
                    self.add_item(section, line)
            else:
                self.unmatched += 1


# ── Public API ────────────────────────────────────────────────────────────────

def create_empty_dataframe() -> pd.DataFrame:
    """Return an empty DataFrame with all project record columns."""
    return pd.DataFrame(columns=COLUMNS)


def add_record(df: pd.DataFrame, record: dict) -> pd.DataFrame:
    """Append a single hand-written record (dict of column -> value)."""
    new_row = pd.DataFrame([record], columns=df.columns)
    return pd.concat([df, new_row], ignore_index=True)


def parse_docx(filepath: str) -> pd.DataFrame:
    """Read one Word document and return a DataFrame with one row per project."""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")
    doc = Document(filepath)
    parser = _Parser()
    for block in _iter_blocks(doc):
        if isinstance(block, Paragraph):
            parser.feed_paragraph(block.text)
        else:
            parser.feed_table(block)
    source = os.path.basename(filepath)
    rows = [rec.to_row(source) for rec in parser.finish()]
    df = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)
    print(f"✔  {source}: {len(df)} project(s) found, "
          f"{int(df['Parse Warnings'].notna().sum())} with warnings")
    return df


def parse_path(path: str) -> pd.DataFrame:
    """Parse one .docx file, or every .docx file in a folder."""
    if os.path.isdir(path):
        files = sorted(f for f in glob.glob(os.path.join(path, "*.docx"))
                       if not os.path.basename(f).startswith("~$"))
        if not files:
            raise FileNotFoundError(f"No .docx files found in '{path}'")
        return pd.concat([parse_docx(f) for f in files], ignore_index=True)
    return parse_docx(path)


# ── Export ────────────────────────────────────────────────────────────────────

def save_to_excel(df: pd.DataFrame, output_path: str):
    """Save the DataFrame to Excel with a frozen header and readable widths."""
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Records")
        sheet = writer.sheets["Records"]
        sheet.freeze_panes = "C2"
        for i, column in enumerate(df.columns, start=1):
            sample = [len(str(v)) for v in df[column].dropna()][:200]
            width = min(max(12, max([len(str(column))] + sample) + 2), 45)
            sheet.column_dimensions[sheet.cell(row=1, column=i).column_letter].width = width
    print(f"✔  Records saved → {output_path}")


def save_to_csv(df: pd.DataFrame, output_path: str):
    """Save the DataFrame to a CSV file."""
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    df.to_csv(output_path, index=False)
    print(f"✔  Records saved → {output_path}")


# ── CLI Entry Point ───────────────────────────────────────────────────────────

def parse_args():
    parser = argparse.ArgumentParser(
        description="Turn Word documents of EIA/consultancy projects into a records table."
    )
    parser.add_argument("--input", default=None,
                        help="Path to a .docx file or a folder of .docx files "
                             "(omit to export a blank template)")
    parser.add_argument("--output", default="output/records.xlsx",
                        help="Output file (default: output/records.xlsx)")
    parser.add_argument("--format", choices=["xlsx", "csv"], default="xlsx",
                        help="Output format (default: xlsx)")
    parser.add_argument("--show-text", action="store_true",
                        help="Also print the raw text of a single input file")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()

    if args.input:
        if args.show_text and os.path.isfile(args.input):
            display_text(extract_text_from_docx(args.input))
        records = parse_path(args.input)
        flagged = int(records["Parse Warnings"].notna().sum())
        print(f"\n✔  {len(records)} project record(s) built from {args.input}")
        if flagged:
            print(f"⚠  {flagged} record(s) have warnings: check the 'Parse Warnings' column.")
    else:
        print("ℹ  No input file provided — exporting a blank template.")
        records = create_empty_dataframe()

    out = args.output
    if args.format == "csv":
        save_to_csv(records, os.path.splitext(out)[0] + ".csv")
    else:
        save_to_excel(records, out)
