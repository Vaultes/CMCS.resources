#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
First Time NADAC Rates - Combine Script
=========================================

Combines the newly published "First Time NADAC" Excel file with the
existing production export CSV, and writes a single combined CSV.
Works on both macOS and Windows.

USAGE

    macOS (Terminal):      python3 first_time_nadac_rates.py
    Windows (Command Prompt):  python first_time_nadac_rates.py

    No arguments are needed. For each file, the script:

      - Looks in the script's folder (and the current folder) for a likely
        match and offers it as the default.
      - Lets you drag and drop a different file into the window, or type
        its path. File names with spaces work on both macOS and Windows.

    It then asks you to name the output file. Press Enter to accept the
    suggested name: the production export's naming convention with today's
    date (e.g. "nadac_first_time_07232026.csv" becomes
    "nadac_first_time_12222026.csv" when run on December 22, 2026), saved
    in the production file's folder.

    Optional overrides:

    -i / --input        Path to the new NADAC Excel (.xlsx) file.
    -p / --prodExport    Path to the production export (.csv) file.
    -o / --output        Output CSV filename or path.
    -x / --xsv            Path to the xsv tool, if not on your PATH.
"""

import argparse
import numbers
import pathlib
import re
import shutil
import subprocess
import sys
import unicodedata
from datetime import date, datetime

import pandas as pd

# ---------------------------------------------------------------------------
# Operating system detection
# ---------------------------------------------------------------------------
IS_WINDOWS = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"
OS_NAME = "Windows" if IS_WINDOWS else ("macOS" if IS_MAC else "Linux")
PY_CMD = "python" if IS_WINDOWS else "python3"
TERMINAL_NAME = "Command Prompt" if IS_WINDOWS else "Terminal"
XSV_NAME = "xsv.exe" if IS_WINDOWS else "xsv"

# Older Windows consoles can crash when printing special characters in file
# names. This makes them print a placeholder instead.
try:
    sys.stdout.reconfigure(errors="replace")
except AttributeError:
    pass

# ---------------------------------------------------------------------------
# Defaults - edit these if you want to hardcode either file instead of
# relying on auto-detection and prompts.
# ---------------------------------------------------------------------------
DEFAULT_INPUT = None  # leave as None to auto-detect / prompt for the .xlsx file
DEFAULT_PROD_EXPORT = None  # leave as None to auto-detect / prompt for the .csv file

# Prefix used for this script's fallback output name, so auto-detection
# knows to ignore those files when looking for the production export CSV.
OUTPUT_FILENAME_PREFIX = "first-time-nadac-"

# Production export files are named like "nadac_first_time_07232026.csv"
PROD_NAME_PREFIX = "nadac_first_time"

SCRIPT_DIR = pathlib.Path(__file__).resolve().parent

DATE_COLUMN = "As of Date"

# Known differences between the posted Excel headers and the production CSV
# headers. Keys are compared after normalization (see header_key), so
# differences in case, spacing, and punctuation are already handled.
KNOWN_RENAMES = {
    "brief indication description": "Brief Indication/Description",
    "number of active ndcs in rate group":
        "Number of Active NDCs Within The RateGroup That Are On The Covered Outpatient Drug File",
}

INTERACTIVE = sys.stdin.isatty()
PROMPTED = False  # set in main() when the script asks the user for anything


# ---------------------------------------------------------------------------
# General helpers
# ---------------------------------------------------------------------------
def fail(message: str):
    print(message, flush=True)
    if PROMPTED and INTERACTIVE:
        input("Press Enter to close...")
    sys.exit(1)


def permission_hint(path: pathlib.Path, action: str) -> str:
    if IS_MAC:
        return (f"**** Error: macOS blocked {TERMINAL_NAME} from {action} {path}.\n"
                "    This is usually a macOS privacy setting. Open System Settings > "
                "Privacy & Security > Files and Folders (or Full Disk Access), turn on "
                f"access for {TERMINAL_NAME}, then quit and reopen {TERMINAL_NAME} and "
                "run the script again.\n"
                "    If the file is open in Excel, close it and try again.")
    if IS_WINDOWS:
        return (f"**** Error: Windows blocked the script from {action} {path}.\n"
                "    Close the file if it is open in Excel or another program. If it is "
                "stored in OneDrive or SharePoint, make sure it has finished syncing, "
                "then try again.")
    return f"**** Error: Permission denied when {action} {path}."


def ask_yes_no(question: str, default: bool = False) -> bool:
    suffix = " [Y/n]: " if default else " [y/N]: "
    while True:
        answer = input(question + suffix).strip().lower()
        if not answer:
            return default
        if answer in ("y", "yes"):
            return True
        if answer in ("n", "no"):
            return False
        print("    Please answer y or n.")


# ---------------------------------------------------------------------------
# Path handling: drag and drop, typed paths, and spaces on macOS and Windows
# ---------------------------------------------------------------------------
def clean_path_text(text: str) -> str:
    # Windows Command Prompt wraps dragged paths in quotes, PowerShell may add
    # a leading "& ", and paths copied from Word, Outlook, or Teams can contain
    # curly "smart" quotes.
    text = text.strip()
    if text.startswith("& "):
        text = text[2:].strip()
    text = text.strip().strip('"\'\u201c\u201d\u2018\u2019').strip()
    # The macOS (and Linux) Terminal escapes spaces and special characters with
    # a backslash when a file is dragged in, e.g. "My\ File.xlsx". Remove those
    # escapes. Skipped on Windows, where the backslash is the folder separator.
    if not IS_WINDOWS:
        text = re.sub(r"\\(.)", r"\1", text)
    return text


def join_arg_pieces(pieces):
    # Rejoins an unquoted command-line value that was split at its spaces
    if pieces is None:
        return None
    return clean_path_text(" ".join(pieces))


def normalize_name(text: str) -> str:
    # macOS stores accented characters in a different form than what you type,
    # so both are converted to the same form before comparing. Every kind of
    # space is treated as one regular space, and case is ignored.
    text = unicodedata.normalize("NFC", text)
    return re.sub(r"\s+", " ", text).strip().casefold()


def names_match(typed: str, actual: str) -> bool:
    typed_norm = normalize_name(typed)
    actual_norm = normalize_name(actual)
    if "?" not in typed_norm:
        return typed_norm == actual_norm
    # A "?" in the typed text usually means the console garbled a special
    # character. Treat it as a one-character wildcard.
    pattern = "".join("." if ch == "?" else re.escape(ch) for ch in typed_norm)
    return re.fullmatch(pattern, actual_norm) is not None


def resolve_loose_path(text: str):
    """Find the file even if its spaces or hidden characters don't match exactly."""
    path = pathlib.Path(text).expanduser()
    try:
        if path.is_file():
            return path
    except PermissionError:
        fail(permission_hint(path, "reading"))
    if path.is_absolute():
        current, remaining = pathlib.Path(path.parts[0]), path.parts[1:]
    else:
        current, remaining = pathlib.Path.cwd(), path.parts
    for part in remaining:
        exact = current / part
        if exact.exists():
            current = exact
            continue
        try:
            matches = [entry for entry in current.iterdir() if names_match(part, entry.name)]
        except PermissionError:
            fail(permission_hint(current, "reading the folder"))
        except OSError:
            return None
        if len(matches) != 1:
            return None
        current = matches[0]
    if current.is_file():
        print(f"    Matched to: {current}", flush=True)
        return current
    return None


def explain_missing(raw: str):
    candidate = pathlib.Path(raw).expanduser()
    print(f"    File not found: {candidate}")
    print(f"    Exact text received: {raw!r}")
    folder = candidate.parent
    if not folder.is_dir():
        print(f"    The folder itself was not found: {folder}")
        return
    first_word = ""
    if candidate.stem:
        first_word = normalize_name(candidate.stem).split(" ")[0].replace("?", "")
    similar = []
    if first_word:
        try:
            for entry in folder.iterdir():
                if entry.is_file() and first_word in normalize_name(entry.name):
                    similar.append(entry.name)
        except OSError:
            similar = []
    if similar:
        print("    Similar files in that folder (hidden characters shown):")
        for name in similar[:10]:
            print(f"      {name!r}")
    else:
        print("    No similarly named files were found in that folder.")


def prompt_for_path(label: str, allowed_suffixes, suggestion=None) -> pathlib.Path:
    print(f"\nDrag and drop the {label} into this {TERMINAL_NAME} window, or type its full path,")
    print("then press Enter. Spaces in the name are fine. (Type q to quit.)")
    if suggestion is not None:
        print("Or just press Enter to use the file found automatically:")
        print(f"    {suggestion}")
    while True:
        raw = clean_path_text(input("> "))
        if raw.lower() == "q":
            fail("Cancelled by user.")
        if not raw:
            if suggestion is not None:
                print(f"    Using: {suggestion}", flush=True)
                return suggestion
            print("    A file is required.")
            continue
        candidate = resolve_loose_path(raw)
        if candidate is None:
            explain_missing(raw)
            continue
        if candidate.suffix.lower() not in allowed_suffixes:
            print(f"    Expected a {' or '.join(allowed_suffixes)} file, but got '{candidate.suffix}'.")
            continue
        print(f"    Using: {candidate}", flush=True)
        return candidate


# ---------------------------------------------------------------------------
# Auto-detection (offered as the default when prompting)
# ---------------------------------------------------------------------------
def search_dirs():
    dirs = []
    for folder in (SCRIPT_DIR, pathlib.Path.cwd().resolve()):
        if folder not in dirs:
            dirs.append(folder)
    return dirs


def newest_first(candidates, kind: str):
    if not candidates:
        return None
    candidates.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    if len(candidates) > 1:
        print(f"Note: multiple {kind} files found:")
        for f in candidates:
            print(f"    {f}")
        print(f"The most recently modified one is: {candidates[0].name}")
    return candidates[0]


def find_input_excel():
    """
    Find the newly posted NADAC Excel file, which arrives with a long,
    date-stamped name (e.g. "20260819_First_Time_NADACs_Posting_-_August_2026.xlsx").
    Ignores Excel lock files (starting with "~$").
    """
    candidates = []
    for folder in search_dirs():
        for pattern in ("*.xlsx", "*.xlsm"):
            for f in folder.glob(pattern):
                if not f.name.startswith("~$") and f not in candidates:
                    candidates.append(f)
    return newest_first(candidates, ".xlsx")


def find_prod_csv():
    """
    Find the production export CSV, named like "nadac_first_time_07232026.csv"
    or "nadac_first_time_07232026 (1).csv". Prefers that naming pattern, and
    falls back to any other .csv that isn't a fallback output file.
    """
    all_csvs = []
    for folder in search_dirs():
        for f in folder.glob("*.csv"):
            if not f.name.startswith(OUTPUT_FILENAME_PREFIX) and f not in all_csvs:
                all_csvs.append(f)
    preferred = [f for f in all_csvs if f.stem.lower().startswith(PROD_NAME_PREFIX)]
    return newest_first(preferred or all_csvs, "production export .csv")


def get_file(current, label: str, allowed_suffixes, finder) -> pathlib.Path:
    global PROMPTED
    if current is not None:
        found = resolve_loose_path(str(current))
        if found is not None:
            return found
        print(f"**** Warning: The {label} was not found.")
        explain_missing(str(current))
    suggestion = finder()
    if INTERACTIVE:
        PROMPTED = True
        return prompt_for_path(label, allowed_suffixes, suggestion)
    if suggestion is not None:
        print(f"Using {label}: {suggestion}")
        return suggestion
    fail(f"**** Error: No {label} was found and no terminal is available to ask for it.")


# ---------------------------------------------------------------------------
# Column and value handling
# ---------------------------------------------------------------------------
def header_key(value) -> str:
    # Compares headers while ignoring case, spacing, punctuation, hidden
    # characters, and byte-order marks.
    text = unicodedata.normalize("NFKC", str(value)).casefold()
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def find_column(columns, wanted: str):
    wanted_key = header_key(wanted)
    for column in columns:
        if header_key(column) == wanted_key:
            return column
    return None


def build_rename_map(columns, prod_columns) -> dict:
    prod_by_key = {header_key(c): c for c in prod_columns}
    mapping = {}
    for column in columns:
        key = header_key(column)
        if key in prod_by_key:
            target = prod_by_key[key]
        elif key in KNOWN_RENAMES:
            known = KNOWN_RENAMES[key]
            target = prod_by_key.get(header_key(known), known)
        else:
            continue
        if target != column:
            mapping[column] = target
    return mapping


def is_blank(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def format_cell(value) -> str:
    # Writes numbers the way the production CSV stores them: whole numbers
    # without ".0" (e.g. Package Size "30", not "30.0"), decimals without
    # trailing zeros or scientific notation.
    if is_blank(value):
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, numbers.Number):
        rounded = round(float(value), 10)
        if rounded.is_integer():
            return str(int(rounded))
        return f"{rounded:.10f}".rstrip("0").rstrip(".")
    return str(value).strip()


def excel_serial_to_text(serial: float) -> str:
    moment = pd.Timestamp("1899-12-30") + pd.to_timedelta(float(serial), unit="D")
    return moment.strftime("%m/%d/%Y")


def convert_one_date(value):
    """Returns (text, ok). ok is False when the value couldn't be read as a date."""
    if is_blank(value):
        return "", True
    if isinstance(value, (datetime, date)):
        return value.strftime("%m/%d/%Y"), True
    if isinstance(value, numbers.Number) and not isinstance(value, bool):
        if 20000 < float(value) < 80000:
            return excel_serial_to_text(value), True
        return str(value), False
    text = str(value).strip()
    if re.fullmatch(r"\d+(\.\d+)?", text) and 20000 < float(text) < 80000:
        return excel_serial_to_text(float(text)), True
    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return text, False
    return parsed.strftime("%m/%d/%Y"), True


def normalize_dates(series: "pd.Series", label: str) -> "pd.Series":
    cache = {}
    failures = []
    results = []
    for value in series:
        key = (type(value).__name__, str(value))
        if key not in cache:
            cache[key] = convert_one_date(value)
            if not cache[key][1]:
                failures.append(str(value))
        results.append(cache[key][0])
    if failures:
        print(f"**** Warning: {len(failures)} '{DATE_COLUMN}' value(s) in the {label} could not be "
              "read as dates and were left unchanged. Examples:")
        for example in failures[:5]:
            print(f"      {example!r}")
    return pd.Series(results, index=series.index)


# ---------------------------------------------------------------------------
# Loading files
# ---------------------------------------------------------------------------
def load_prod_csv(path: pathlib.Path) -> "pd.DataFrame":
    print("Reading production export CSV...", flush=True)
    try:
        try:
            # "utf-8-sig" removes the hidden byte-order mark some exports start
            # with, which would otherwise attach itself to the first header.
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        except UnicodeDecodeError:
            print("**** Note: production CSV is not UTF-8 encoded; retrying as latin-1.")
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="latin-1")
    except PermissionError:
        fail(permission_hint(path, "reading"))
    df.columns = [str(c).replace("\ufeff", "").strip() for c in df.columns]
    return df


def load_new_excel(path: pathlib.Path, prod_columns) -> "pd.DataFrame":
    """
    Reads the posted Excel file and finds the real header row, which may sit
    below title or note rows, on whichever sheet best matches production.
    """
    print("Reading new NADAC Excel file...", flush=True)
    try:
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    except PermissionError:
        fail(permission_hint(path, "reading"))

    known_keys = {header_key(c) for c in prod_columns} | set(KNOWN_RENAMES)
    best = None  # (score, sheet name, row index)
    for sheet_name, raw in sheets.items():
        for row_index in range(min(len(raw), 30)):
            keys = {header_key(v) for v in raw.iloc[row_index].tolist() if not is_blank(v)}
            score = len(keys & known_keys)
            if best is None or score > best[0]:
                best = (score, sheet_name, row_index)

    if best is None or best[0] < 3:
        found = []
        for sheet_name, raw in sheets.items():
            if len(raw):
                first_row = [format_cell(v) for v in raw.iloc[0].tolist() if not is_blank(v)]
                found.append(f"    Sheet '{sheet_name}', first row: {first_row}")
        fail("**** Error: Could not find a header row in the new Excel file that matches the "
             "production file's columns.\n" + "\n".join(found))

    score, sheet_name, row_index = best
    raw = sheets[sheet_name]
    header = []
    for number, value in enumerate(raw.iloc[row_index].tolist()):
        header.append(f"Unnamed {number}" if is_blank(value) else str(value).strip())

    df = raw.iloc[row_index + 1:].copy()
    df.columns = header
    empty_unnamed = [c for c in df.columns if c.startswith("Unnamed ") and df[c].map(is_blank).all()]
    df = df.drop(columns=empty_unnamed)

    # Drop blank rows and note rows (rows with only one filled cell, such as
    # footnotes below the data)
    filled_counts = df.apply(lambda row: sum(not is_blank(v) for v in row), axis=1)
    removed = int((filled_counts <= 1).sum())
    df = df[filled_counts > 1].reset_index(drop=True)

    if row_index > 0 or len(sheets) > 1:
        print(f"    Found the column headers on row {row_index + 1} of sheet '{sheet_name}'.")
    if removed:
        print(f"    Skipped {removed} blank or note row(s) in the Excel file.")
    return df


# ---------------------------------------------------------------------------
# Output naming
# ---------------------------------------------------------------------------
def same_file(a: pathlib.Path, b: pathlib.Path) -> bool:
    try:
        return a.resolve() == b.resolve()
    except OSError:
        return False


def suggest_output_path(prod_path: pathlib.Path, run_date: datetime):
    """
    Replaces the date in the production file's name with the date the script
    is run, keeping the same naming convention, date format, and folder.
    Returns (path, matched).
    """
    stem = re.sub(r"\s*\(\d+\)$", "", prod_path.stem)  # drop " (1)" browser suffixes
    for match in re.finditer(r"(?<!\d)\d{8}(?!\d)", stem):
        token = match.group()
        for fmt in ("%m%d%Y", "%Y%m%d"):
            try:
                moment = datetime.strptime(token, fmt)
            except ValueError:
                continue
            if not 2000 <= moment.year <= 2100:
                continue
            new_stem = stem[:match.start()] + run_date.strftime(fmt) + stem[match.end():]
            suggested = prod_path.with_name(new_stem + ".csv")
            if same_file(suggested, prod_path):
                # The production file was already named with today's date, so
                # add a suffix to avoid overwriting it.
                suggested = prod_path.with_name(new_stem + "_updated.csv")
            return suggested, True
    fallback = f"{OUTPUT_FILENAME_PREFIX}{run_date.strftime('%m%d%Y')}.csv"
    return prod_path.parent / fallback, False


def choose_output_path(cli_output, input_path, prod_path, start_time) -> pathlib.Path:
    global PROMPTED
    suggested, matched = suggest_output_path(prod_path, start_time)

    if cli_output is not None:
        path = pathlib.Path(cli_output).expanduser()
        if path.suffix.lower() != ".csv":
            path = path.with_name(path.name + ".csv")
        if same_file(path, input_path) or same_file(path, prod_path):
            fail("**** Error: The output file can't have the same name as an input file.")
        return path

    if not INTERACTIVE:
        print(f"Using output file: {suggested}")
        return suggested

    PROMPTED = True
    if not matched:
        print("\nNote: Could not find a date in the production file's name, so the "
              "default name uses the standard prefix with today's date.")
    while True:
        print("\nType a name for the output file, or press Enter to accept today's file name:")
        print(f"    {suggested.name}")
        print(f"(Saved in: {suggested.parent})")
        raw = clean_path_text(input("> "))
        if not raw:
            path = suggested
        else:
            path = pathlib.Path(raw).expanduser()
            if not path.is_absolute() and str(path.parent) == ".":
                # A bare file name goes in the same folder as the production file
                path = suggested.parent / path.name
            if path.suffix.lower() != ".csv":
                path = path.with_name(path.name + ".csv")

        if same_file(path, input_path) or same_file(path, prod_path):
            print("    That name matches one of the input files. Please choose a different name.")
            continue
        if path.exists() and not ask_yes_no(f"    {path.name} already exists. Overwrite it?"):
            continue
        return path


# ---------------------------------------------------------------------------
# Command-line arguments
# ---------------------------------------------------------------------------
def parse_args():
    parser = argparse.ArgumentParser(
        description="Combine new NADAC First Time rates with the production export. "
                    "Works on macOS and Windows. Paths with spaces work with or without quotes."
    )
    # nargs="+" lets an unquoted path with spaces arrive as several pieces,
    # which are joined back together in main().
    parser.add_argument("-i", "--input", nargs="+", default=None,
                        help="Path to the new NADAC Excel (.xlsx) file. If omitted, you will be "
                             "prompted, with the auto-detected file offered as the default.")
    parser.add_argument("-p", "--prodExport", nargs="+", default=None,
                        help="Path to the existing production export (.csv) file. If omitted, you "
                             "will be prompted, with the auto-detected file offered as the default.")
    parser.add_argument("-o", "--output", nargs="+", default=None,
                        help="Output CSV filename or path. If omitted, you will be prompted, with "
                             "the production file's naming convention and today's date as the default.")
    parser.add_argument("-x", "--xsv", nargs="+", default=None,
                        help=f"Path to {XSV_NAME}, if it's not already on your PATH")
    return parser.parse_args()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    startTime = datetime.now()
    print("Script started at:", startTime)
    print(f"Running on {OS_NAME} with Python {sys.version.split()[0]}")

    args = parse_args()

    input_arg = join_arg_pieces(args.input) or DEFAULT_INPUT
    prod_arg = join_arg_pieces(args.prodExport) or DEFAULT_PROD_EXPORT
    output_arg = join_arg_pieces(args.output)
    xsv_arg = join_arg_pieces(args.xsv)

    # -----------------------------------------------------------------
    # Choose the two input files
    # -----------------------------------------------------------------
    inputPath = get_file(input_arg, "new NADAC Excel file (.xlsx)",
                         (".xlsx", ".xlsm"), find_input_excel)
    prodPath = get_file(prod_arg, "production export CSV file",
                        (".csv",), find_prod_csv)

    print("\nNew NADAC file:      ", inputPath)
    print("Production export:   ", prodPath)

    # -----------------------------------------------------------------
    # Choose the output file
    # -----------------------------------------------------------------
    outputPath = choose_output_path(output_arg, inputPath, prodPath, startTime)

    # -----------------------------------------------------------------
    # Load production export CSV (everything as text to avoid dtype surprises)
    # -----------------------------------------------------------------
    prodDataFrame = load_prod_csv(prodPath)

    # -----------------------------------------------------------------
    # Load new NADAC Excel file and match its columns to production
    # -----------------------------------------------------------------
    newDataFrame = load_new_excel(inputPath, prodDataFrame.columns)
    rename_map = build_rename_map(newDataFrame.columns, prodDataFrame.columns)
    if rename_map:
        newDataFrame = newDataFrame.rename(columns=rename_map)

    # -----------------------------------------------------------------
    # Format As of Date as MM/DD/YYYY in both files
    # -----------------------------------------------------------------
    prod_date_col = find_column(prodDataFrame.columns, DATE_COLUMN)
    date_col = prod_date_col or DATE_COLUMN
    new_date_col = find_column(newDataFrame.columns, date_col)

    if new_date_col is None:
        fail(f"**** Error: The new Excel file has no '{date_col}' column.\n"
             f"    Columns found: {list(newDataFrame.columns)}")
    if new_date_col != date_col:
        newDataFrame = newDataFrame.rename(columns={new_date_col: date_col})

    newDataFrame[date_col] = normalize_dates(newDataFrame[date_col], "new Excel file")
    if prod_date_col is not None:
        prodDataFrame[prod_date_col] = normalize_dates(prodDataFrame[prod_date_col], "production file")
    else:
        print(f"**** Warning: The production file has no '{DATE_COLUMN}' column; "
              "its dates were left as is.")

    # Format every other value in the new file the way production stores it
    # (this also keeps Package Size as "30" rather than "30.0")
    for column in newDataFrame.columns:
        if column != date_col:
            newDataFrame[column] = newDataFrame[column].map(format_cell)

    newRowCount = len(newDataFrame)
    prodRowCount = len(prodDataFrame)
    expectedRowCount = newRowCount + prodRowCount

    print(f"New file contains:        {newRowCount} rows")
    print(f"Production file contains: {prodRowCount} rows")

    # -----------------------------------------------------------------
    # Combine
    # -----------------------------------------------------------------
    missing_in_new = set(prodDataFrame.columns) - set(newDataFrame.columns)
    missing_in_prod = set(newDataFrame.columns) - set(prodDataFrame.columns)
    if missing_in_new or missing_in_prod:
        print("**** Warning: column mismatch between files.")
        if missing_in_new:
            print("    Columns in production but not in new file:", sorted(missing_in_new))
        if missing_in_prod:
            print("    Columns in new file but not in production:", sorted(missing_in_prod))

    combinedDataFrame = pd.concat([prodDataFrame, newDataFrame], ignore_index=True)
    column_order = list(prodDataFrame.columns)
    column_order += [c for c in newDataFrame.columns if c not in column_order]
    combinedDataFrame = combinedDataFrame[column_order].fillna("")
    combinedRowCount = len(combinedDataFrame)

    # -----------------------------------------------------------------
    # Row count check
    # -----------------------------------------------------------------
    difference = expectedRowCount - combinedRowCount
    if difference != 0:
        print(f"**** Warning: Row count mismatch! Expected {expectedRowCount}, got {combinedRowCount} "
              f"(difference: {difference}).")
    else:
        print("Row count check passed: combined file has the expected number of rows.")

    # -----------------------------------------------------------------
    # Write output
    # -----------------------------------------------------------------
    try:
        outputPath.parent.mkdir(parents=True, exist_ok=True)
        combinedDataFrame.to_csv(outputPath, index=False, encoding="utf-8-sig")
    except PermissionError:
        fail(permission_hint(outputPath, "writing"))
    print("Combined file written to:", outputPath.resolve())

    # -----------------------------------------------------------------
    # Auto-run xsv count as a second, independent row-count check
    # -----------------------------------------------------------------
    xsv_path = xsv_arg or shutil.which("xsv") or shutil.which("xsv.exe")
    if xsv_path:
        try:
            result = subprocess.run(
                [xsv_path, "count", str(outputPath)],
                capture_output=True, text=True, check=True,
            )
            xsv_count = int(result.stdout.strip())
            print(f"xsv count reports: {xsv_count} data rows (+1 header row = {xsv_count + 1} total lines)")
            if xsv_count != combinedRowCount:
                print("**** Warning: xsv count does not match pandas row count. Investigate the output file.")
            else:
                print("xsv count matches pandas row count.")
        except Exception as error:
            print(f"**** Note: could not run xsv automatically ({error}). "
                  f"You can run it manually: xsv count \"{outputPath}\"")
    else:
        print(f"Note: {XSV_NAME} not found on PATH. To verify the row count manually, run:")
        print(f'    xsv count "{outputPath}"')
        example = "C:\\xsv\\xsv.exe" if IS_WINDOWS else "/usr/local/bin/xsv"
        print(f"(Or pass its location with -x, e.g. -x {example})")

    endTime = datetime.now()
    print("Script finished at:", endTime)
    print("Total processing time:", endTime - startTime)

    if PROMPTED and INTERACTIVE:
        input("Press Enter to close...")


if __name__ == "__main__":
    main()
