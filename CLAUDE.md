# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project overview

Excel/CSV data processing CLI tool (`xltool`). Two-file Python project: a CLI frontend and a pandas-based processing engine. The code targets a Java developer learning Python — detailed Java-vs-Python syntax comments throughout serve as teaching material.

## Commands

```bash
# Create venv and install deps (one-time)
python -m venv venv
.\venv\Scripts\activate; pip install -r requirements.txt

# Run the CLI
python cli.py --help
python cli.py read data.xlsx --head 10
python cli.py clean data.xlsx -o out.xlsx --drop-dupes --strip
python cli.py filter data.xlsx -o out.xlsx -c salary --op ge -v 10000
python cli.py sort data.xlsx -o out.xlsx --by department,name
python cli.py transform data.xlsx -o out.xlsx --select col1,col2 --rename old=new
python cli.py merge left.xlsx right.xlsx -o out.xlsx --on id --how left
python cli.py groupby data.xlsx -o out.xlsx --by dept --target salary --agg mean
python cli.py stats data.xlsx --describe --nulls --corr
```

No tests, linting, or build pipeline exist yet.

## Architecture

**Two-layer design with strict separation:**

### `processor.py` — Data engine
- `ExcelProcessor` class: all methods are `@staticmethod`, no instance state. Pass DataFrames in, get DataFrames back.
- Reads/writes files (xlsx, csv, tsv), auto-detecting format by file extension.
- Methods grouped by category: I/O → info → cleaning → filtering → sorting → column transforms → joins/merges → grouping/pivot → statistics.
- Every method that filters/transforms calls `.reset_index(drop=True)` on the result.
- Filter methods follow a naming convention: `filter_<operator>` (eq, ne, gt, ge, lt, le, contains, not_contains, between, in, not_in, isna, notna, by_regex, by_index, columns).

### `cli.py` — CLI frontend
- Uses `argparse` with subparsers (one per command): info, read, sheets, clean, filter, sort, transform, merge, vlookup, concat, groupby, pivot, stats, convert, sample.
- `_write_file()`: writes output, auto-detects format from extension.
- `_show()`: prints DataFrame to console with pandas display options.
- `_parse_kv_pairs()`: parses `"key1=val1,key2=val2"` string format used by rename, replace, etc.
- Routes commands via `if/elif` chain (no switch-case in Python).

### Data flow

```
CLI args → argparse → EP.read(file) → pd.DataFrame → EP.method(df, ...) → EP.write(df, output)
```

All intermediate data stays in memory as pandas DataFrames. No streaming or chunked processing.

## Key conventions

- All `ExcelProcessor` methods return new DataFrames rather than mutating in place. When mutation is needed internally, the method calls `df = df.copy()` first.
- File format is detected by suffix: `.csv` / `.tsv` → `pd.read_csv` / `to_csv`, everything else → `pd.read_excel` / `to_excel`.
- Missing-column tolerance: `drop_column`, `filter_columns`, `vlookup` all use `errors="ignore"` or `if c in df.columns` guards so they don't crash on nonexistent columns.
- The `--sheet` argument defaults to `0` (first sheet), not sheet name. It's cast appropriately by the argparse `type` or passed directly to pandas which accepts both int index and str name.
- Column name lists throughout CLI are comma-separated strings parsed with list comprehension: `[c.strip() for c in s.split(",")]`.
