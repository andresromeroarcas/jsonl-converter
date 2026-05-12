# JSONL Converter

Converts JSONL (JSON Lines) files to **CSV** or **Excel (.xlsx)** format.
Handles single files, multiple files, shell globs, and entire directories.

## Requirements

- Python 3.10+
- `openpyxl` — only needed for Excel output:

```
pip install openpyxl
```

CSV output has no dependencies beyond the standard library.

---

## Usage

```
python jsonl_converter.py FILE_OR_DIR [FILE_OR_DIR ...] [OPTIONS]
```

### Basic examples

| Goal | Command |
|---|---|
| Single file → CSV (default) | `python jsonl_converter.py input.jsonl` |
| Single file → explicit CSV | `python jsonl_converter.py input.jsonl -o output.csv` |
| Single file → Excel (inferred from extension) | `python jsonl_converter.py input.jsonl -o output.xlsx` |
| Single file → Excel (explicit format) | `python jsonl_converter.py input.jsonl --format excel` |
| All `.jsonl` files in a directory → CSV | `python jsonl_converter.py ./my_dir/` |
| All `.jsonl` files in a directory → Excel | `python jsonl_converter.py ./my_dir/ --format excel` |
| Multiple files → separate CSVs in a folder | `python jsonl_converter.py *.jsonl --output-dir ./out` |
| Multiple files → separate Excel files in a folder | `python jsonl_converter.py *.jsonl --output-dir ./out --format excel` |
| Semicolon-delimited CSV (European locale) | `python jsonl_converter.py input.jsonl --delimiter ";"` |
| Flatten nested JSON objects | `python jsonl_converter.py input.jsonl --flatten` |

---

## Options

| Option | Default | Description |
|---|---|---|
| `-o`, `--output OUTPUT` | — | Output file path. Single input only. Format inferred from extension (`.csv` / `.xlsx`). |
| `--output-dir DIR` | same dir as input | Write all output files into this directory. |
| `--format csv\|excel` | `csv` | Force output format, overriding extension detection. |
| `--flatten` | off | Flatten nested objects using dot notation. See below. |
| `--delimiter CHAR` | `,` | CSV field separator. Use `;` for European locales. |
| `--encoding ENC` | `utf-8` | Input and output file encoding. |

---

## Format detection

The output format is resolved in this order of priority:

1. `--format` flag (explicit, always wins)
2. Extension of the `-o`/`--output` file (`.xlsx` → Excel, `.csv` → CSV)
3. Default: **CSV**

---

## Directory input

Passing a directory expands to all `*.jsonl` files inside it (non-recursive, sorted alphabetically). A warning is printed if the directory contains no `.jsonl` files.

You can mix files and directories in the same command:

```
python jsonl_converter.py file.jsonl ./more_files/ other.jsonl --format excel
```

---

## Flattening nested objects

With `--flatten`, nested JSON objects are expanded into dot-separated column names:

```json
{"id": 1, "address": {"city": "Berlin", "zip": "10115"}}
```

becomes:

| id | address.city | address.zip |
|----|-------------|-------------|
| 1  | Berlin      | 10115       |

Arrays are always serialised as a JSON string regardless of `--flatten`.

---

## Column handling

- Columns are collected from **all records** in the file, preserving first-seen order.
- Records missing a key produce an empty cell for that column — no errors.
- Non-scalar values (dicts, lists) that survive after optional flattening are serialised as JSON strings.

---

## Excel output details

- Styled header row: white bold text on dark blue background, frozen at row 1
- Alternating row shading for readability
- Column widths auto-sized based on content (capped at 60 characters)
- Row heights auto-sized based on content length
- All cells have thin borders and top-aligned, wrapped text
- Sheet is named `Data`

---

## Error handling

Invalid lines (malformed JSON or non-object values) are skipped with a warning printed to stderr. The rest of the file is still converted. The final summary reports how many lines were skipped.
