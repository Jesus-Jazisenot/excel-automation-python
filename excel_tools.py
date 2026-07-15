#!/usr/bin/env python3
"""
excel_tools — a small, practical toolkit to automate boring Excel/CSV work.

Sub-commands:
    merge    Combine many Excel/CSV files into one file
    clean    Remove duplicates, trim whitespace and drop empty rows
    report   Build a summary report (totals per category) with a chart
    split    Split one file into several, one per value of a column

Every command works with both .xlsx and .csv files.

Examples:
    python excel_tools.py merge  data/*.xlsx            -o merged.xlsx
    python excel_tools.py clean  merged.xlsx            -o clean.xlsx
    python excel_tools.py report sales.xlsx  --group Region --value Amount
    python excel_tools.py split  sales.xlsx  --by Region -o by_region/
"""
import argparse
import glob
import os
import sys

import pandas as pd


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def _read(path):
    """Read a .csv or .xlsx into a DataFrame."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return pd.read_csv(path)
    if ext in (".xlsx", ".xls"):
        return pd.read_excel(path)
    raise ValueError(f"Unsupported file type: {path}")


def _write(df, path):
    """Write a DataFrame to .csv or .xlsx, creating folders as needed."""
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        df.to_csv(path, index=False)
    else:
        df.to_excel(path, index=False)
    print(f"[✓] Wrote {len(df)} rows -> {path}")


def _expand(patterns):
    """Turn a list of paths/globs into a flat list of real files."""
    files = []
    for p in patterns:
        matches = glob.glob(p)
        files.extend(matches if matches else [p])
    files = [f for f in files if os.path.isfile(f)]
    if not files:
        sys.exit("No input files found.")
    return files


# --------------------------------------------------------------------------- #
# Commands
# --------------------------------------------------------------------------- #
def cmd_merge(args):
    files = _expand(args.inputs)
    frames = []
    for f in files:
        df = _read(f)
        if args.source_column:
            df[args.source_column] = os.path.basename(f)
        frames.append(df)
        print(f"    + {f} ({len(df)} rows)")
    merged = pd.concat(frames, ignore_index=True)
    _write(merged, args.out)


def cmd_clean(args):
    df = _read(args.input)
    before = len(df)

    # trim whitespace on text columns
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].astype(str).str.strip()

    df = df.replace({"nan": pd.NA, "": pd.NA})
    df = df.dropna(how="all")           # drop fully empty rows
    df = df.drop_duplicates()           # drop exact duplicate rows

    print(f"    removed {before - len(df)} empty/duplicate rows")
    _write(df, args.out)


def cmd_report(args):
    df = _read(args.input)
    if args.group not in df.columns or args.value not in df.columns:
        sys.exit(f"Columns '{args.group}' / '{args.value}' not found. "
                 f"Available: {list(df.columns)}")

    df[args.value] = pd.to_numeric(df[args.value], errors="coerce")
    summary = (df.groupby(args.group)[args.value]
                 .agg(["sum", "mean", "count"])
                 .round(2)
                 .sort_values("sum", ascending=False)
                 .reset_index())
    summary.columns = [args.group, "total", "average", "count"]
    print("\n" + summary.to_string(index=False) + "\n")

    # write an .xlsx with the table and a bar chart
    with pd.ExcelWriter(args.out, engine="openpyxl") as writer:
        summary.to_excel(writer, index=False, sheet_name="Report")
        _add_bar_chart(writer, summary, args.group)
    print(f"[✓] Report saved -> {args.out}")


def _add_bar_chart(writer, summary, group):
    from openpyxl.chart import BarChart, Reference
    ws = writer.sheets["Report"]
    chart = BarChart()
    chart.title = f"Total by {group}"
    chart.type = "col"
    data = Reference(ws, min_col=2, min_row=1, max_row=len(summary) + 1)
    cats = Reference(ws, min_col=1, min_row=2, max_row=len(summary) + 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "F2")


def cmd_split(args):
    df = _read(args.input)
    if args.by not in df.columns:
        sys.exit(f"Column '{args.by}' not found. Available: {list(df.columns)}")
    os.makedirs(args.out, exist_ok=True)
    for value, chunk in df.groupby(args.by):
        safe = "".join(c if c.isalnum() else "_" for c in str(value))
        path = os.path.join(args.out, f"{safe}.xlsx")
        chunk.to_excel(path, index=False)
        print(f"    {value}: {len(chunk)} rows -> {path}")
    print(f"[✓] Split into folder '{args.out}'")


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def build_parser():
    p = argparse.ArgumentParser(
        description="Automate common Excel/CSV tasks.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    sub = p.add_subparsers(dest="command", required=True)

    m = sub.add_parser("merge", help="combine many files into one")
    m.add_argument("inputs", nargs="+", help="files or globs, e.g. data/*.xlsx")
    m.add_argument("-o", "--out", default="merged.xlsx")
    m.add_argument("--source-column", metavar="NAME",
                   help="add a column with each row's source filename")
    m.set_defaults(func=cmd_merge)

    c = sub.add_parser("clean", help="remove duplicates and blank rows")
    c.add_argument("input")
    c.add_argument("-o", "--out", default="clean.xlsx")
    c.set_defaults(func=cmd_clean)

    r = sub.add_parser("report", help="summary totals + chart")
    r.add_argument("input")
    r.add_argument("--group", required=True, help="column to group by")
    r.add_argument("--value", required=True, help="numeric column to sum")
    r.add_argument("-o", "--out", default="report.xlsx")
    r.set_defaults(func=cmd_report)

    s = sub.add_parser("split", help="split into one file per column value")
    s.add_argument("input")
    s.add_argument("--by", required=True, help="column to split on")
    s.add_argument("-o", "--out", default="split/")
    s.set_defaults(func=cmd_split)

    return p


def main():
    args = build_parser().parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
