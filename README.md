# 📊 Excel Automation Toolkit (Python)

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

A small, practical command-line toolkit that automates the boring, repetitive Excel work:
**merge** dozens of files, **clean** messy data, build **summary reports with charts**, and
**split** a big sheet into many. Works with both `.xlsx` and `.csv`.

Turn an hour of manual copy-paste into a single command.

---

## ✨ Commands

| Command | What it does |
|---|---|
| `merge` | Combine many Excel/CSV files into one (optionally tag each row with its source file) |
| `clean` | Trim whitespace, drop blank rows and remove duplicate rows |
| `report` | Group by a column, total a numeric column, and save an Excel report **with a bar chart** |
| `split` | Split one file into several — one file per value of a column |

## 🚀 Usage

```bash
# Install
pip install -r requirements.txt

# Merge every file in a folder into one workbook
python excel_tools.py merge data/*.xlsx -o merged.xlsx --source-column file

# Clean a messy export (duplicates + blank rows + stray spaces)
python excel_tools.py clean merged.xlsx -o clean.xlsx

# Build a totals-per-region report with a chart
python excel_tools.py report examples/sample_sales.csv --group Region --value Amount

# Split a sheet into one file per region
python excel_tools.py split examples/sample_sales.csv --by Region -o by_region/
```

## 📄 Example

Running the report on the included sample data:

```
Region  total  average  count
  East 810.00   270.00      3
 North 421.50   105.38      4
  West 345.75   172.88      2
 South 345.25   115.08      3

[✓] Report saved -> report.xlsx
```

The saved `report.xlsx` contains the table above **plus an auto-generated bar chart**.

Try it yourself with the file in [`examples/sample_sales.csv`](examples/sample_sales.csv).

## 🛠️ How it works

Built on [pandas](https://pandas.pydata.org/) and [openpyxl](https://openpyxl.readthedocs.io/).
Each command is a thin, readable wrapper so it's easy to adapt to your exact spreadsheet.
Need a custom rule (specific columns, formats, formulas, or a scheduled run)? That's exactly
the kind of thing I build for clients.

---

<p align="center">
Built by <b><a href="https://github.com/Jesus-Jazisenot">Jesús Antonio</a></b> · Python developer · Excel &amp; data automation · available for freelance work 💬
</p>
