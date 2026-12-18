"""Free mode: the same check -> notify -> permission -> fix -> report flow,
without calling Claude. Costs nothing and needs no API key.

    python free_mode.py path/to/your_file.xlsx

What's different from the AI agent (agent.py):
  - The order of checks is fixed in code. Every check runs on every column,
    instead of Claude choosing what to look at.
  - It can't read written insights or judge whether something makes sense.
    Instead it prints pivot-style totals so you can compare your insights
    against the numbers yourself.
  - The report is built from a template, not written by Claude.

Comparing the two is a good way to see what the "brain" adds to an agent.
"""
import json
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

from permission import ask_permission
from tools import Workbook, _is_blank, _is_number, _show, _text_to_number

MONEY_WORDS = re.compile(r"revenue|amount|sales|price|cost|total|income|profit|fee|paid", re.I)
ID_WORDS = re.compile(r"(^|\s|_)id$|identifier|number$|no\.?$|code$", re.I)


def naira(n):
    return f"{n:,.0f}" if isinstance(n, (int, float)) else str(n)


def check(wb: Workbook):
    """Run every check. Returns (fixable issues, things only to flag)."""
    fixable, flags = [], []

    def add_fix(problem, proposed_fix, action):
        fixable.append({"id": str(len(fixable) + 1), "problem": problem,
                        "proposed_fix": proposed_fix, "_action": action})

    for sheet, df in wb.tables.items():
        cols = [c for c in df.columns if c != "_row"]

        # Whole-row duplicates
        dups = wb.find_duplicates(sheet)
        if dups["extra_copies"]:
            rows = [g["excel_rows"] for g in dups["groups"][:5]]
            add_fix(f"{sheet}: {dups['extra_copies']} exact duplicate rows (e.g. Excel rows {rows})",
                    "remove the extra copies, keep the first",
                    dict(fix="remove_duplicate_rows", sheet=sheet))

        for col in cols:
            s = df[col]
            filled = [v for v in s if not _is_blank(v)]
            if not filled:
                continue
            numbers = sum(1 for v in filled if _is_number(v))
            texts = [v for v in filled if isinstance(v, str)]

            # Numbers stored as text (only in columns that are mostly numbers)
            hidden = wb.find_numbers_stored_as_text(sheet, col)
            if hidden["count"] and numbers >= len(filled) / 2:
                ex = ", ".join(e["stored_text"] for e in hidden["examples"][:3])
                add_fix(f"{sheet} / {col}: {hidden['count']} numbers stored as text (e.g. {ex}). "
                        f"Sums and pivots leave out {naira(hidden['total_value_left_out_of_sums'])}",
                        "convert them to real numbers",
                        dict(fix="text_to_number", sheet=sheet, column=col))

            # Extra spaces
            spaced = sum(1 for t in texts if t != re.sub(r"\s+", " ", t.strip()))
            if spaced and numbers < len(filled) / 2:
                add_fix(f"{sheet} / {col}: {spaced} cells with extra spaces",
                        "remove spaces at the start and end, and double spaces",
                        dict(fix="trim_spaces", sheet=sheet, column=col))

            # Same value written different ways
            groups = {}
            for t in texts:
                clean = re.sub(r"\s+", " ", t.strip())
                groups.setdefault(clean.lower(), Counter())[t] += 1
            variants = [g for g in groups.values() if len(g) > 1]
            if variants and numbers < len(filled) / 2:
                mapping, shown = {}, []
                for g in variants:
                    forms = Counter()
                    for original, c in g.items():
                        forms[re.sub(r"\s+", " ", original.strip())] += c
                    best = forms.most_common(1)[0][0]
                    for original in g:
                        for form in (original, re.sub(r"\s+", " ", original.strip())):
                            if form != best:
                                mapping[form] = best
                    shown.append(" / ".join(repr(o) for o in g) + f" -> '{best}'")
                add_fix(f"{sheet} / {col}: same value written different ways: " + "; ".join(shown[:4]),
                        "change every version to the most common spelling",
                        dict(fix="standardise_values", sheet=sheet, column=col, mapping=mapping))

            # Short codes like "M" / "F" next to full words: flag, don't guess
            distinct = {re.sub(r"\s+", " ", t.strip()) for t in texts}
            if len(distinct) <= 15:
                short = [d for d in distinct if len(d) == 1 and
                         any(o.lower().startswith(d.lower()) and len(o) > 1 for o in distinct)]
                if short:
                    flags.append(f"{sheet} / {col}: single-letter values {short} alongside full words. "
                                 "They may be abbreviations (e.g. M = Male). Decide and replace them yourself.")

            # Blanks
            blank = int(s.map(_is_blank).sum())
            if blank:
                rows = [int(r) for r in df.loc[s.map(_is_blank), "_row"]][:8]
                flags.append(f"{sheet} / {col}: {blank} blank cells (Excel rows {rows}"
                             f"{'...' if blank > 8 else ''})")

            # Repeated IDs
            if ID_WORDS.search(col) and len(set(map(str, filled))) > 0.8 * len(filled):
                d = wb.find_duplicates(sheet, [col])
                if d["extra_copies"]:
                    flags.append(f"{sheet} / {col}: {d['extra_copies']} IDs appear more than once "
                                 f"(e.g. {[g['key'][0] for g in d['groups'][:4]]}). Check whether they're "
                                 "true duplicates or valid repeat records.")

            # Outliers and future dates
            if numbers >= len(filled) / 2 or any(isinstance(v, datetime) for v in filled):
                o = wb.find_outliers(sheet, col)
                if isinstance(o, dict):
                    if o.get("outliers"):
                        vals = [naira(x["value"]) for x in o["outliers"][:5]]
                        lo, hi = o["normal_range"]
                        flags.append(f"{sheet} / {col}: {o['outlier_count']} values far from most rows "
                                     f"(usual range {naira(max(lo, 0))} to {naira(hi)}, e.g. {vals}). "
                                     "They may be real (an expensive service) or typing errors.")
                    if o.get("future_dates"):
                        flags.append(f"{sheet} / {col}: {len(o['future_dates'])} dates in the future "
                                     f"(e.g. {[x['value'] for x in o['future_dates'][:3]]})")

    return fixable, flags


def pivot_totals(wb: Workbook):
    """Pivot-style totals: each money column by each small category column."""
    pivots = []
    for sheet, df in wb.tables.items():
        cols = [c for c in df.columns if c != "_row"]
        money = [c for c in cols if MONEY_WORDS.search(c)]
        cats = [c for c in cols if c not in money and not ID_WORDS.search(c) and 2 <= df[c].map(
            lambda v: re.sub(r"\s+", " ", v.strip()).lower() if isinstance(v, str) else v
        ).dropna().nunique() <= 12]
        for m in money:
            for c in cats:
                pivots.append((sheet, c, m, wb.summarise(sheet, c, m)))
    return pivots


def write_report(wb, fixable, approved, flags, pivots, out_dir):
    lines = [f"# Data quality report: {wb.path.name}",
             f"_Free mode, {datetime.now():%Y-%m-%d %H:%M}. Original file not changed._", ""]
    lines += ["## Fixed (you approved)", ""]
    done = [f for f in fixable if f["id"] in approved]
    lines += [f"- {f['problem']}. **Fix:** {f['proposed_fix']}." for f in done] or ["- Nothing."]
    lines += ["", "## Found but not fixed (you declined)", ""]
    skipped = [f for f in fixable if f["id"] not in approved]
    lines += [f"- {f['problem']}." for f in skipped] or ["- Nothing."]
    lines += ["", "## Needs your judgment", ""]
    lines += [f"- {f}" for f in flags] or ["- Nothing."]
    lines += ["", "## Pivot check", "",
              "Totals from the data after the fixes you approved. 'Pivot shows' counts real "
              "numbers only, like an Excel pivot. 'Incl. text numbers' adds numbers still stored "
              "as text. Compare these with any insights you've written: free mode can't read "
              "insights for you, but the AI agent can.", ""]
    for sheet, cat, val, res in pivots:
        a, b = res["like_excel_pivot_real_numbers_only"], res["if_text_numbers_were_fixed"]
        lines += [f"**{sheet}: {val} by {cat}**", "", f"| {cat} | Pivot shows | Incl. text numbers |",
                  "|---|---:|---:|"]
        lines += [f"| {_show(k)} | {naira(a.get(k, 0))} | {naira(b.get(k, 0))} |" for k in b]
        lines += [""]
    if wb.fix_log:
        lines += ["## Change log", ""] + [f"- {m}" for m in wb.fix_log]
    path = out_dir / f"{wb.path.stem}_report.md"
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


def main(path):
    wb = Workbook(path)
    out_dir = wb.path.parent / "agent_output"
    out_dir.mkdir(exist_ok=True)

    # 1. CHECK
    print(f"Checking {wb.path.name} ({len(wb.tables)} data sheets)...")
    fixable, flags = check(wb)

    # 2. NOTIFY
    print(f"\nFound {len(fixable)} fixable problems and {len(flags)} things that need your judgment.\n")
    print("NEEDS YOUR JUDGMENT (won't be changed automatically):")
    for f in flags:
        print(f"  - {f}")

    # 3. ASK PERMISSION
    approved = []
    if fixable:
        result = ask_permission(wb, [{k: v for k, v in f.items() if k != "_action"} for f in fixable])
        approved = json.loads(result)["approved"]

    # 4. FIX (trim spaces before standardising spellings)
    order = {"trim_spaces": 0, "standardise_values": 1, "text_to_number": 2, "remove_duplicate_rows": 3}
    for f in sorted((f for f in fixable if f["id"] in approved), key=lambda f: order[f["_action"]["fix"]]):
        print("  " + wb.apply_fix(f["id"], **f["_action"]))
    if approved:
        print("  " + wb.save_cleaned_copy(out_dir))

    # 5. REPORT
    report = write_report(wb, fixable, approved, flags, pivot_totals(wb), out_dir)
    print(f"\nReport saved to {report}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Usage: python free_mode.py path/to/file.xlsx")
    main(sys.argv[1])
