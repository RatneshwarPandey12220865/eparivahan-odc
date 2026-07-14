"""
Simple Excel-in / Excel-out runner for the E-Parivahan ODC check.

Usage
-----
    python run.py                      # reads vehicles.xlsx in this folder
    python run.py my_vehicles.xlsx     # reads a specific file
    python run.py my_vehicles.xlsx B   # use column "B" (name or 0-based index)

The input file's first column (or the one you name) must hold the vehicle
numbers. A real Edge/Chromium window opens while scraping — don't close it.

Outputs (written next to this script):
    e-parivahan_results.xlsx       # one row per vehicle with all details
    e-parivahan_unprocessed.xlsx   # vehicles that failed after all retries
"""

import sys

import pandas as pd

from crawler import RESULT_COLUMNS, run_crawler_sync

# Windows consoles default to cp1252, which cannot print the ✓/✗/→ characters
# used in the progress logs — force UTF-8 so printing never crashes the run.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def load_vehicle_list(path: str, column) -> list[str]:
    """Read, clean, upper-case and de-duplicate the vehicle numbers."""
    df = pd.read_excel(path)
    if df.empty:
        raise ValueError("The input file has no rows.")

    # Pick the column: a name, a 0-based index, or default to the first column.
    if column is None:
        col = df.columns[0]
    elif column in df.columns:
        col = column
    elif str(column).isdigit():
        col = df.columns[int(column)]
    else:
        raise ValueError(f"Column {column!r} not found. Columns: {list(df.columns)}")

    seen: set[str] = set()
    cleaned: list[str] = []
    for raw in df[col].astype(str):
        v = raw.strip().upper()
        if not v or v.lower() == "nan" or v in seen:
            continue
        seen.add(v)
        cleaned.append(v)
    return cleaned


def main() -> None:
    in_path = sys.argv[1] if len(sys.argv) > 1 else "vehicles.xlsx"
    column = sys.argv[2] if len(sys.argv) > 2 else None

    try:
        vehicles = load_vehicle_list(in_path, column)
    except FileNotFoundError:
        print(f"Input file not found: {in_path}")
        sys.exit(1)
    except Exception as exc:
        print(f"Could not read {in_path}: {exc}")
        sys.exit(1)

    if not vehicles:
        print("No vehicle numbers found in the file.")
        sys.exit(1)

    print(f"Loaded {len(vehicles)} unique vehicle number(s) from {in_path}.")
    print("Starting — a browser window will open. Please don't close it.\n")

    processed, unprocessed = run_crawler_sync(
        vehicles,
        progress_cb=print,   # short status lines
        log=print,           # verbose trace
        headless=False,
    )

    results_path = "e-parivahan_results.xlsx"
    pd.DataFrame(processed, columns=RESULT_COLUMNS).to_excel(results_path, index=False)
    print(f"\nSaved {len(processed)} row(s)  →  {results_path}")

    if unprocessed:
        unproc_path = "e-parivahan_unprocessed.xlsx"
        pd.DataFrame(unprocessed, columns=["Vehicle No"]).to_excel(unproc_path, index=False)
        print(f"Saved {len(unprocessed)} unprocessed  →  {unproc_path}")

    print(
        f"\nDone — processed: {len(processed)}  |  unprocessed: {len(unprocessed)}"
    )


if __name__ == "__main__":
    main()
