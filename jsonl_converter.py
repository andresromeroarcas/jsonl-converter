#!/usr/bin/env python3
"""
JSONL Converter  --  CSV and Excel output
Converts one or more JSONL (JSON Lines) files to CSV or Excel format.

Format is inferred from the output file extension (.csv / .xlsx),
or set explicitly with --format.

Usage:
    python jsonl_converter.py input.jsonl                                  # CSV (default)
    python jsonl_converter.py input.jsonl -o output.csv                   # explicit CSV
    python jsonl_converter.py input.jsonl -o output.xlsx                  # Excel (inferred)
    python jsonl_converter.py input.jsonl --format excel                  # explicit Excel
    python jsonl_converter.py ./my_dir/                                    # all .jsonl in dir -> CSV
    python jsonl_converter.py ./my_dir/ --format excel                    # all .jsonl in dir -> Excel
    python jsonl_converter.py *.jsonl --output-dir ./out                  # batch CSV
    python jsonl_converter.py *.jsonl --output-dir ./out --format excel   # batch Excel
    python jsonl_converter.py input.jsonl --flatten --delimiter ";"       # CSV options
"""

import argparse
import csv
import json
import sys
from pathlib import Path


# ---------------------------------------------------------------------------
# Shared utilities
# ---------------------------------------------------------------------------

def flatten_dict(d: dict, parent_key: str = "", sep: str = ".") -> dict:
    """Recursively flatten a nested dictionary."""
    items = {}
    for k, v in d.items():
        new_key = f"{parent_key}{sep}{k}" if parent_key else k
        if isinstance(v, dict):
            items.update(flatten_dict(v, new_key, sep=sep))
        elif isinstance(v, list):
            items[new_key] = json.dumps(v, ensure_ascii=False)
        else:
            items[new_key] = v
    return items


def collect_all_keys(records: list[dict], flatten: bool) -> list[str]:
    """Collect all unique keys across all records, preserving first-seen order."""
    seen: dict[str, bool] = {}
    for record in records:
        row = flatten_dict(record) if flatten else record
        for key in row:
            if key not in seen:
                seen[key] = True
    return list(seen.keys())


def load_jsonl(input_path: Path, encoding: str) -> tuple[list[dict], int]:
    """
    Parse a JSONL file into a list of dicts.

    Returns:
        (records, errors_skipped)
    """
    records: list[dict] = []
    errors_skipped = 0

    with input_path.open(encoding=encoding) as f:
        for line_num, line in enumerate(f, 1):
            line = line.strip()
            if not line:
                continue
            try:
                obj = json.loads(line)
                if not isinstance(obj, dict):
                    print(
                        f"  !  Line {line_num}: expected JSON object, got "
                        f"{type(obj).__name__} -- skipped.",
                        file=sys.stderr,
                    )
                    errors_skipped += 1
                    continue
                records.append(obj)
            except json.JSONDecodeError as e:
                print(
                    f"  !  Line {line_num}: JSON decode error ({e}) -- skipped.",
                    file=sys.stderr,
                )
                errors_skipped += 1

    return records, errors_skipped


def safe_row(record: dict, flatten: bool) -> dict:
    """Return a dict with all non-scalar values JSON-serialised."""
    row = flatten_dict(record) if flatten else record
    return {
        k: (json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v)
        for k, v in row.items()
    }


# ---------------------------------------------------------------------------
# CSV writer
# ---------------------------------------------------------------------------

def write_csv(
    records: list[dict],
    output_path: Path,
    flatten: bool = False,
    delimiter: str = ",",
    encoding: str = "utf-8",
) -> None:
    fieldnames = collect_all_keys(records, flatten)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", newline="", encoding=encoding) as f:
        writer = csv.DictWriter(
            f,
            fieldnames=fieldnames,
            delimiter=delimiter,
            extrasaction="ignore",
            quoting=csv.QUOTE_MINIMAL,
        )
        writer.writeheader()
        for record in records:
            writer.writerow(safe_row(record, flatten))


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

def write_excel(
    records: list[dict],
    output_path: Path,
    flatten: bool = False,
) -> None:
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        print(
            "ERROR: openpyxl is required for Excel output.  "
            "Install it with:  pip install openpyxl",
            file=sys.stderr,
        )
        sys.exit(1)

    # -- style constants ---------------------------------------------------
    HEADER_FILL = PatternFill("solid", start_color="2F5496")
    HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    CELL_FONT   = Font(name="Arial", size=10)
    ALT_FILL    = PatternFill("solid", start_color="EBF3FB")
    THIN_SIDE   = Side(style="thin", color="BFBFBF")
    CELL_BORDER = Border(
        left=THIN_SIDE, right=THIN_SIDE,
        top=THIN_SIDE,  bottom=THIN_SIDE,
    )
    MAX_COL_WIDTH = 60

    fieldnames = collect_all_keys(records, flatten)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.freeze_panes = "A2"

    # -- headers -----------------------------------------------------------
    for col_idx, name in enumerate(fieldnames, start=1):
        cell = ws.cell(row=1, column=col_idx, value=name)
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = CELL_BORDER
    ws.row_dimensions[1].height = 22

    # -- data rows ---------------------------------------------------------
    for row_num, record in enumerate(records, start=2):
        row_data = safe_row(record, flatten)
        alt = row_num % 2 == 0
        for col_idx, name in enumerate(fieldnames, start=1):
            value = row_data.get(name, "")
            cell = ws.cell(row=row_num, column=col_idx, value=value)
            cell.font      = CELL_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border    = CELL_BORDER
            if alt:
                cell.fill = ALT_FILL

    # -- column widths (heuristic) -----------------------------------------
    for col_idx, name in enumerate(fieldnames, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(name)
        for record in records:
            val = str(safe_row(record, flatten).get(name, ""))
            # approximate width: cap each cell at MAX_COL_WIDTH
            max_len = max(max_len, min(len(val), MAX_COL_WIDTH))
        ws.column_dimensions[col_letter].width = min(max_len + 2, MAX_COL_WIDTH)

    # -- row heights (heuristic) -------------------------------------------
    for row_num, record in enumerate(records, start=2):
        row_data = safe_row(record, flatten)
        max_lines = 1
        for name in fieldnames:
            val = str(row_data.get(name, ""))
            col_width = ws.column_dimensions[get_column_letter(fieldnames.index(name) + 1)].width
            lines = max(1, len(val) // int(col_width) + val.count("\n") + 1)
            max_lines = max(max_lines, lines)
        ws.row_dimensions[row_num].height = max(15, min(max_lines * 14, 120))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


# ---------------------------------------------------------------------------
# Core conversion dispatcher
# ---------------------------------------------------------------------------

def convert(
    input_path: Path,
    output_path: Path,
    fmt: str,
    flatten: bool,
    delimiter: str,
    encoding: str,
) -> tuple[int, int]:
    """
    Convert a single JSONL file.

    Returns:
        (rows_written, errors_skipped)
    """
    records, errors_skipped = load_jsonl(input_path, encoding)

    if not records:
        print(f"  !  No valid records found in {input_path.name}.", file=sys.stderr)
        return 0, errors_skipped

    if fmt == "csv":
        write_csv(records, output_path, flatten=flatten, delimiter=delimiter, encoding=encoding)
    else:
        write_excel(records, output_path, flatten=flatten)

    return len(records), errors_skipped


# ---------------------------------------------------------------------------
# Input resolution
# ---------------------------------------------------------------------------

def resolve_inputs(raw_inputs: list[str]) -> list[Path]:
    """
    Expand each input argument:
      - directory -> all *.jsonl files inside it (non-recursive, sorted)
      - file      -> that file as-is
    Aborts if a path does not exist.
    """
    paths: list[Path] = []
    for arg in raw_inputs:
        p = Path(arg)
        if p.is_dir():
            found = sorted(p.glob("*.jsonl"))
            if not found:
                print(f"Warning: no .jsonl files found in directory '{p}'", file=sys.stderr)
            paths.extend(found)
        elif p.exists():
            paths.append(p)
        else:
            print(f"Error: path not found: {p}", file=sys.stderr)
            sys.exit(1)
    return paths


# ---------------------------------------------------------------------------
# Format detection
# ---------------------------------------------------------------------------

def detect_format(output: str | None, fmt: str | None) -> str:
    """Return 'csv' or 'excel', preferring explicit --format over extension."""
    if fmt:
        return fmt
    if output:
        ext = Path(output).suffix.lower()
        if ext in (".xlsx", ".xls"):
            return "excel"
    return "csv"


def default_extension(fmt: str) -> str:
    return ".xlsx" if fmt == "excel" else ".csv"


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Convert JSONL file(s) to CSV or Excel.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        metavar="FILE_OR_DIR",
        help=(
            "Input JSONL file(s) or directory. "
            "Directories are expanded to all *.jsonl files they contain."
        ),
    )
    parser.add_argument(
        "-o", "--output",
        metavar="OUTPUT",
        help="Output file (single input only). Format inferred from extension.",
    )
    parser.add_argument(
        "--output-dir",
        metavar="DIR",
        help="Directory for output files (default: same directory as each input).",
    )
    parser.add_argument(
        "--format",
        choices=["csv", "excel"],
        metavar="FORMAT",
        help="Output format: csv or excel (overrides extension detection).",
    )
    parser.add_argument(
        "--flatten",
        action="store_true",
        help="Flatten nested JSON objects using dot notation (e.g. address.city).",
    )
    # CSV-only options
    parser.add_argument(
        "--delimiter",
        default=",",
        metavar="CHAR",
        help="CSV field delimiter (default: comma). Use ';' for European locales.",
    )
    parser.add_argument(
        "--encoding",
        default="utf-8",
        metavar="ENC",
        help="File encoding (default: utf-8).",
    )

    args = parser.parse_args()
    input_paths = resolve_inputs(args.inputs)

    if not input_paths:
        print("Error: no JSONL files to process.", file=sys.stderr)
        sys.exit(1)

    if args.output and len(input_paths) > 1:
        print("Error: --output can only be used with a single input file.", file=sys.stderr)
        sys.exit(1)

    fmt = detect_format(args.output, args.format)
    ext = default_extension(fmt)

    # -- convert -----------------------------------------------------------
    total_rows = 0
    total_errors = 0

    for input_path in input_paths:
        if args.output:
            output_path = Path(args.output)
        elif args.output_dir:
            output_path = Path(args.output_dir) / input_path.with_suffix(ext).name
        else:
            output_path = input_path.with_suffix(ext)

        print(f"Converting: {input_path}  ->  {output_path}  [{fmt}]")
        rows, errors = convert(
            input_path,
            output_path,
            fmt=fmt,
            flatten=args.flatten,
            delimiter=args.delimiter,
            encoding=args.encoding,
        )
        print(f"  OK  {rows} rows written" + (f", {errors} lines skipped" if errors else ""))
        total_rows += rows
        total_errors += errors

    if len(input_paths) > 1:
        print(f"\nDone. Total: {total_rows} rows written, {total_errors} lines skipped.")


if __name__ == "__main__":
    main()
