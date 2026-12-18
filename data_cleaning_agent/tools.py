"""Step 4: the tools.

Claude can think, but it cannot open a file on its own. Tools are ordinary
Python functions that we let it call. For each tool we write:

  1. the function that does the work, and
  2. a short description (the "schema") that tells Claude what the tool does
     and what inputs it needs. Claude reads the description to decide when to
     use the tool.

The Workbook class below holds the spreadsheet in memory. The original file is
only ever read, never written.
"""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pandas as pd

MAX_LIST = 40  # longest list of rows we send back to Claude in one answer


# ---------------------------------------------------------------- helpers

def _is_blank(v) -> bool:
    return (v is None or (isinstance(v, float) and v != v)  # v != v is only true for NaN
            or (isinstance(v, str) and v.strip() == ""))


def _apply(s: pd.Series, fn) -> pd.Series:
    """Like s.map(fn), but keeps empty cells as None (pandas would turn them into NaN)."""
    return pd.Series([fn(v) for v in s], index=s.index, dtype=object)


def _is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


_CURRENCY = r"(?:[₦$£€]|NGN|USD|GBP|EUR)"
_NUM_TEXT = re.compile(rf"^{_CURRENCY}?\s*-?[\d,]*\.?\d+\s*$", re.I)


def _text_to_number(v):
    """Return the number hidden in a text cell like ' 12,500 ' or '₦4500', else None."""
    if not isinstance(v, str):
        return None
    s = v.strip()
    if not s or not _NUM_TEXT.match(s):
        return None
    s = re.sub(rf"{_CURRENCY}|[,\s]", "", s, flags=re.I)
    try:
        n = float(s)
    except ValueError:
        return None
    return int(n) if n.is_integer() else n


def _kind(v) -> str:
    if _is_blank(v):
        return "blank"
    if _is_number(v):
        return "number"
    if isinstance(v, (datetime, date)):
        return "date"
    if isinstance(v, str):
        return "number stored as text" if _text_to_number(v) is not None else "text"
    return type(v).__name__


def _changed(old: pd.Series, new: pd.Series) -> int:
    """Count cells whose value really changed (pandas treats None != None as True)."""
    return sum(1 for a, b in zip(old, new) if not (a is b or a == b))


def _show(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, str):
        return repr(v) if v != v.strip() else v
    return v


# ---------------------------------------------------------------- workbook

class Workbook:
    """The spreadsheet, loaded into memory as one table per sheet."""

    def __init__(self, path: str | Path):
        self.path = Path(path)
        self.raw: dict[str, list[tuple]] = {}      # every cell, for irregular sheets
        self.tables: dict[str, pd.DataFrame] = {}  # sheets that look like a table
        self.header_row: dict[str, int] = {}
        self.changed: set[str] = set()
        self.approved: dict[str, str] = {}         # issue id -> proposed fix
        self.fix_log: list[str] = []
        self._load()

    # Reading -------------------------------------------------------------
    def _load(self):
        if self.path.suffix.lower() == ".csv":
            df = pd.read_csv(self.path, dtype=object, keep_default_na=False)
            rows = [tuple(df.columns)] + [tuple(r) for r in df.itertuples(index=False)]
            rows = [tuple(None if c == "" else c for c in r) for r in rows]
            self.raw[self.path.stem] = rows
        else:
            # data_only=True gives the last calculated value of a formula,
            # which is what the analyst sees in Excel.
            wb = openpyxl.load_workbook(self.path, data_only=True, read_only=True)
            for ws in wb.worksheets:
                rows, empty_run = [], 0
                for r in ws.iter_rows(values_only=True):
                    rows.append(r)
                    empty_run = empty_run + 1 if all(_is_blank(c) for c in r) else 0
                    if empty_run > 500:  # Excel says the sheet is huge but it's empty
                        break
                while rows and all(_is_blank(c) for c in rows[-1]):
                    rows.pop()
                self.raw[ws.title] = rows
            wb.close()
        for name, rows in self.raw.items():
            df, header = self._as_table(rows)
            if df is not None:
                self.tables[name] = df
                self.header_row[name] = header

    @staticmethod
    def _as_table(rows):
        """Treat a sheet as a table if its first filled row looks like column headers."""
        for i, r in enumerate(rows):
            filled = [c for c in r if not _is_blank(c)]
            if not filled:
                continue
            if len(filled) < 3 or not all(isinstance(c, str) for c in filled):
                return None, None
            width = max(j for j, c in enumerate(r) if not _is_blank(c)) + 1
            cols, seen = [], Counter()
            for j in range(width):
                name = str(r[j]).strip() if not _is_blank(r[j]) else f"Column {j + 1}"
                seen[name] += 1
                cols.append(name if seen[name] == 1 else f"{name} ({seen[name]})")
            data = []
            for k, row in enumerate(rows[i + 1:], start=i + 2):
                vals = list(row[:width]) + [None] * (width - len(row))
                if all(_is_blank(v) for v in vals):
                    continue
                data.append([k] + vals)
            if len(data) < 5:
                return None, None
            df = pd.DataFrame(data, columns=["_row"] + cols, dtype=object)
            # drop columns that are completely empty
            keep = ["_row"] + [c for c in cols if not df[c].map(_is_blank).all()]
            return df[keep], i + 1
        return None, None

    def _table(self, sheet: str) -> pd.DataFrame:
        if sheet not in self.tables:
            raise ValueError(
                f"'{sheet}' is not a data table. Tables: {list(self.tables)}. "
                "Use read_cells for other sheets."
            )
        return self.tables[sheet]

    def _column(self, sheet: str, column: str) -> pd.Series:
        df = self._table(sheet)
        if column not in df.columns:
            raise ValueError(f"No column '{column}' in '{sheet}'. Columns: {list(df.columns[1:])}")
        return df[column]

    # Tools: looking ------------------------------------------------------
    def list_sheets(self):
        out = []
        for name, rows in self.raw.items():
            if name in self.tables:
                df = self.tables[name]
                out.append({
                    "sheet": name, "type": "data table",
                    "header_row": self.header_row[name], "rows": len(df),
                    "columns": list(df.columns[1:]),
                    "first_rows": [
                        {c: _show(v) for c, v in r.items() if c != "_row"}
                        for r in df.head(3).to_dict("records")
                    ],
                })
            else:
                text = [str(c) for r in rows[:15] for c in r if not _is_blank(c)][:25]
                out.append({"sheet": name, "type": "other (pivot, notes, dashboard...)",
                            "filled_rows": len(rows), "first_values": text})
        return out

    def read_cells(self, sheet: str, first_row: int = 1, last_row: int = 40):
        if sheet not in self.raw:
            raise ValueError(f"No sheet '{sheet}'. Sheets: {list(self.raw)}")
        last_row = min(last_row, first_row + 79)
        out = []
        for n, r in enumerate(self.raw[sheet][first_row - 1:last_row], start=first_row):
            cells = {openpyxl.utils.get_column_letter(j + 1): _show(c)
                     for j, c in enumerate(r) if not _is_blank(c)}
            if cells:
                out.append({"row": n, "cells": cells})
        return out

    def profile_column(self, sheet: str, column: str):
        s = self._column(sheet, column)
        kinds = Counter(s.map(_kind))
        nums = [v for v in s if _is_number(v)]
        texts = [v for v in s if isinstance(v, str)]
        dates = [v for v in s if isinstance(v, (datetime, date))]
        out = {"rows": len(s), "value_types": dict(kinds),
               "distinct_values": int(s.map(lambda v: _show(v) if not _is_blank(v) else None).nunique())}
        if nums:
            out.update(min=min(nums), max=max(nums), mean=round(sum(nums) / len(nums), 2),
                       sum_of_real_numbers=sum(nums))
        if dates:
            out.update(earliest=_show(min(dates)), latest=_show(max(dates)))
        if texts:
            out["text_with_extra_spaces"] = sum(1 for t in texts if t != t.strip())
            out["most_common"] = [[_show(v), c] for v, c in Counter(texts).most_common(15)]
        return out

    def find_numbers_stored_as_text(self, sheet: str, column: str):
        s = self._column(sheet, column)
        df = self._table(sheet)
        hits = [(int(df.at[i, "_row"]), v, _text_to_number(v))
                for i, v in s.items() if _text_to_number(v) is not None]
        return {
            "count": len(hits),
            "total_value_left_out_of_sums": sum(h[2] for h in hits),
            "examples": [{"excel_row": r, "stored_text": repr(t), "number": n}
                         for r, t, n in hits[:MAX_LIST]],
        }

    def find_text_variants(self, sheet: str, column: str):
        s = self._column(sheet, column)
        groups = defaultdict(Counter)
        for v in s:
            if isinstance(v, str) and v.strip():
                groups[re.sub(r"\s+", " ", v.strip().lower())][v] += 1
        variants = [{"same_value_written_as": {repr(k): c for k, c in g.items()}}
                    for g in groups.values() if len(g) > 1]
        return {"groups_with_variants": len(variants), "variants": variants[:MAX_LIST]}

    def find_duplicates(self, sheet: str, columns: list[str] | None = None):
        df = self._table(sheet)
        cols = columns or [c for c in df.columns if c != "_row"]
        for c in cols:
            if c not in df.columns:
                raise ValueError(f"No column '{c}' in '{sheet}'")
        key = df[cols].map(lambda v: _show(v).strip().lower() if isinstance(v, str) else _show(v))
        dup = key.duplicated(keep=False)
        groups = df[dup].groupby([key[c] for c in cols], dropna=False)["_row"].apply(list)
        return {
            "checked_columns": cols,
            "rows_involved": int(dup.sum()),
            "extra_copies": int(key.duplicated().sum()),
            "groups": [{"key": [str(k) for k in (g if isinstance(g, tuple) else (g,))],
                        "excel_rows": [int(r) for r in rows]}
                       for g, rows in list(groups.items())[:MAX_LIST]],
        }

    def find_blanks(self, sheet: str):
        df = self._table(sheet)
        out = {}
        for c in df.columns[1:]:
            mask = df[c].map(_is_blank)
            if mask.any():
                out[c] = {"blank_cells": int(mask.sum()),
                          "excel_rows": [int(r) for r in df.loc[mask, "_row"]][:MAX_LIST]}
        return out or "No blank cells."

    def find_outliers(self, sheet: str, column: str):
        df = self._table(sheet)
        s = self._column(sheet, column)
        nums = pd.Series([v if _is_number(v) else _text_to_number(v) for v in s], index=s.index)
        dates = s[s.map(lambda v: isinstance(v, (datetime, date)))]
        out = {}
        if nums.notna().sum() >= 5:
            n = nums.dropna().astype(float)
            q1, q3 = n.quantile(0.25), n.quantile(0.75)
            lo, hi = q1 - 1.5 * (q3 - q1), q3 + 1.5 * (q3 - q1)
            bad = n[(n < lo) | (n > hi) | (n < 0)]
            out["normal_range"] = [round(float(lo), 2), round(float(hi), 2)]
            out["negative_values"] = int((n < 0).sum())
            out["outliers"] = [{"excel_row": int(df.at[i, "_row"]), "value": nums[i]}
                               for i in bad.index[:MAX_LIST]]
            out["outlier_count"] = int(len(bad))
        if len(dates):
            today = datetime.now()
            future = dates[dates.map(lambda d: d > today)]
            out["future_dates"] = [{"excel_row": int(df.at[i, "_row"]), "value": _show(v)}
                                   for i, v in future.items()][:MAX_LIST]
        return out or "Column has no numbers or dates to check."

    def summarise(self, sheet: str, group_by: str, value_column: str, how: str = "sum"):
        """Recalculate a pivot: total a value column by a category, two ways."""
        df = self._table(sheet)
        for c in (group_by, value_column):
            self._column(sheet, c)
        out = {}
        for label, include_text in (("like_excel_pivot_real_numbers_only", False),
                                    ("if_text_numbers_were_fixed", True)):
            vals = df[value_column].map(
                lambda v: v if _is_number(v) else (_text_to_number(v) if include_text else None))
            grp = pd.DataFrame({"g": df[group_by].map(_show), "v": vals}).dropna(subset=["v"])
            agg = grp.groupby("g")["v"].agg(how).sort_values(ascending=False)
            out[label] = {str(k): round(float(v), 2) for k, v in agg.items()}
        return out

    # Tools: changing (only after permission) ---------------------------
    def apply_fix(self, issue_id: str, fix: str, sheet: str, column: str | None = None,
                  mapping: dict | None = None, columns: list[str] | None = None):
        if issue_id not in self.approved:
            return (f"REFUSED: issue {issue_id} was not approved by the analyst. "
                    f"Approved issues: {list(self.approved) or 'none'}.")
        df = self._table(sheet)
        if fix == "text_to_number":
            s = self._column(sheet, column)
            new = _apply(s, lambda v: v if _text_to_number(v) is None else _text_to_number(v))
            n = _changed(s, new)
            df[column] = new
        elif fix == "trim_spaces":
            s = self._column(sheet, column)
            new = _apply(s, lambda v: re.sub(r"\s+", " ", v.strip()) if isinstance(v, str) else v)
            n = _changed(s, new)
            df[column] = new
        elif fix == "standardise_values":
            s = self._column(sheet, column)
            if not mapping:
                return "standardise_values needs a mapping like {'male': 'Male', 'M': 'Male'}"
            new = _apply(s, lambda v: mapping.get(v, v) if isinstance(v, str) else v)
            n = _changed(s, new)
            df[column] = new
        elif fix == "remove_duplicate_rows":
            cols = columns or [c for c in df.columns if c != "_row"]
            key = df[cols].map(lambda v: _show(v).strip().lower() if isinstance(v, str) else _show(v))
            keep = ~key.duplicated()
            n = int((~keep).sum())
            self.tables[sheet] = df = df[keep].reset_index(drop=True)
        else:
            return f"Unknown fix '{fix}'."
        self.changed.add(sheet)
        msg = f"Issue {issue_id}: {fix} on {sheet}" + (f"/{column}" if column else "") + f", {n} cells/rows changed"
        self.fix_log.append(msg)
        return msg

    def save_cleaned_copy(self, out_dir: Path):
        if not self.changed:
            return "Nothing was changed, so no cleaned copy was written."
        out = out_dir / f"{self.path.stem}_cleaned.xlsx"
        with pd.ExcelWriter(out, engine="openpyxl") as xw:
            for name, df in self.tables.items():
                df.drop(columns="_row").to_excel(xw, sheet_name=name[:31], index=False)
        return f"Saved {out} with {len(self.tables)} data sheets ({', '.join(sorted(self.changed))} cleaned)."


# ---------------------------------------------------------------- schemas
# These descriptions are what Claude reads. Clear descriptions = good tool use.

def _schema(name, description, props=None, required=None):
    return {"name": name, "description": description,
            "input_schema": {"type": "object", "properties": props or {},
                             "required": required or []}}


S = {"type": "string"}
SHEET = {"sheet": {"type": "string", "description": "Sheet name exactly as listed by list_sheets"}}
SHEET_COL = {**SHEET, "column": {"type": "string", "description": "Column header exactly as listed"}}

TOOLS = [
    _schema("list_sheets", "List every sheet: whether it is a data table, its columns, row count and first rows. Call this first."),
    _schema("read_cells", "Read raw cells of any sheet by row number. Use for pivot tables, insight notes and other sheets that are not plain tables. Max 80 rows per call.",
            {**SHEET, "first_row": {"type": "integer"}, "last_row": {"type": "integer"}}, ["sheet"]),
    _schema("profile_column", "Summarise one column: value types (number, text, number stored as text, date, blank), min/max, most common values, cells with extra spaces.",
            SHEET_COL, ["sheet", "column"]),
    _schema("find_numbers_stored_as_text", "List cells in a column that hold a number typed as text, and how much value they leave out of sums and pivots.",
            SHEET_COL, ["sheet", "column"]),
    _schema("find_text_variants", "Find values in a text column that are the same apart from capital letters or spaces, like 'Male', 'male ' and 'MALE'.",
            SHEET_COL, ["sheet", "column"]),
    _schema("find_duplicates", "Find duplicate rows. With no columns, compares whole rows. With columns (e.g. an ID column), finds repeated keys.",
            {**SHEET, "columns": {"type": "array", "items": S}}, ["sheet"]),
    _schema("find_blanks", "Count blank cells in each column of a table.", SHEET, ["sheet"]),
    _schema("find_outliers", "Find unusual numbers (outside 1.5x the interquartile range, or negative) and dates in the future.",
            SHEET_COL, ["sheet", "column"]),
    _schema("summarise", "Recalculate a pivot: total a value column by a category. Returns totals counting only real numbers (what an Excel pivot shows) and totals if text-numbers were fixed. Use this to check written insights.",
            {**SHEET, "group_by": S, "value_column": S,
             "how": {"type": "string", "enum": ["sum", "count", "mean"]}},
            ["sheet", "group_by", "value_column"]),
    _schema("ask_permission", "Show the analyst the fixable problems and ask which to fix. Returns the ids they approved. You must call this before any apply_fix.",
            {"issues": {"type": "array", "items": {
                "type": "object",
                "properties": {"id": S, "problem": S, "proposed_fix": S},
                "required": ["id", "problem", "proposed_fix"]}}},
            ["issues"]),
    _schema("apply_fix", "Apply one fix the analyst approved, to the in-memory copy. fix is one of text_to_number, trim_spaces, standardise_values (needs mapping old->new), remove_duplicate_rows (optional key columns). Refused if the issue was not approved.",
            {"issue_id": S,
             "fix": {"type": "string", "enum": ["text_to_number", "trim_spaces", "standardise_values", "remove_duplicate_rows"]},
             **SHEET, "column": S,
             "mapping": {"type": "object", "additionalProperties": S},
             "columns": {"type": "array", "items": S}},
            ["issue_id", "fix", "sheet"]),
    _schema("save_cleaned_copy", "Save the cleaned data sheets to a new file next to the report. The original file is never touched."),
    _schema("write_report", "Save the final plain-English report as a Markdown file.",
            {"markdown": S}, ["markdown"]),
    _schema("remember", "Save a short note to long-term memory for future files, e.g. a preference the analyst stated or a recurring problem in their data.",
            {"note": S}, ["note"]),
]
