#!/usr/bin/env python3
import argparse
import importlib
import pathlib
import re
import subprocess
import sys
import unicodedata
import pandas
from collections import defaultdict
from datetime import datetime

# ------------------------------------------------------------------------
# Operating system detection
# ------------------------------------------------------------------------
IS_WINDOWS = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"
OS_NAME = "Windows" if IS_WINDOWS else ("macOS" if IS_MAC else "Linux")
PY_CMD = "python" if IS_WINDOWS else "python3"
TERMINAL_NAME = "Command Prompt" if IS_WINDOWS else "Terminal"

# Older Windows consoles can crash when printing special characters in file
# names. This makes them print a placeholder instead.
try:
    sys.stdout.reconfigure(errors="replace")
except AttributeError:
    pass

startTime = datetime.now()
print("Script started at: ", startTime, flush=True)
print(f"Running on {OS_NAME} with Python {sys.version.split()[0]}", flush=True)

parser = argparse.ArgumentParser(
    description="ACA Federal Upper Limit pipeline: read the new monthly extract "
                 "(.xlsx or .csv), fix the known Year/Month column swap, validate "
                 "columns against the production CSV, and combine the two. "
                 "If --input or --prodExport is omitted, the script asks for the "
                 "files interactively (drag and drop or type the path). Works on "
                 "Windows and macOS. File and sheet names with spaces work with "
                 "or without quotes."
)
# nargs="+" lets an unquoted path with spaces arrive as several pieces,
# which are joined back together below.
parser.add_argument("-i", "--input", help="Path to the new monthly data file (.xlsx or .csv). "
                     "If omitted, you will be prompted for it.",
                     nargs="+", default=None)
parser.add_argument("-p", "--prodExport", help="Path to the existing production CSV file "
                     "to append the new monthly data onto. If omitted, you will be prompted "
                     "for it.", nargs="+", default=None)
parser.add_argument("-o", "--output", help="Path to the final combined output CSV. If omitted, "
                     "defaults to 'aca-federal-upper-limits-MMDDYYYY.csv' (today's date) in the "
                     "current directory.", nargs="+", default=None)
parser.add_argument("-s", "--sheet", help="Sheet name/index to read when --input is an "
                     "Excel file (default: first sheet)", nargs="+", default=None)
parser.add_argument("--dedupe", help="Drop exact-duplicate rows from the combined output",
                     action="store_true", default=None)
args = parser.parse_args()

dtype_dict_str = defaultdict(lambda: 'str')

# Interactive mode turns on when either required file was not passed on the
# command line (for example, when the script is double-clicked). When both
# files ARE passed, the script runs without prompts.
INTERACTIVE = sys.stdin.isatty()
PROMPTED = args.input is None or args.prodExport is None


# ------------------------------------------------------------------------
# Helpers for exiting and prompting
# ------------------------------------------------------------------------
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


def strip_column_names(df: "pandas.DataFrame") -> "pandas.DataFrame":
    # Removes stray spaces around column headers
    cleaned = []
    for column in df.columns:
        cleaned.append(str(column).strip())
    df.columns = cleaned
    return df


def clean_path_text(text: str) -> str:
    # Handles typed, dragged, and pasted paths on both Windows and macOS.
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
    # space (non-breaking, narrow, tabs, doubles) is treated as one regular
    # space, and case is ignored.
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


def resolve_loose_path(text: str) -> "pathlib.Path | None":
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


def prompt_for_path(label: str, allowed_suffixes) -> pathlib.Path:
    if not INTERACTIVE:
        fail(f"**** Error: The {label} was not provided and no terminal is available to ask for it.")
    print(f"\nDrag and drop the {label} into this {TERMINAL_NAME} window, or type its full path,")
    print("then press Enter. Spaces in the name are fine. (Type q to quit.)")
    while True:
        raw = clean_path_text(input("> "))
        if raw.lower() == "q":
            fail("Cancelled by user.")
        if not raw:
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


def get_required_file(current, label: str, allowed_suffixes) -> pathlib.Path:
    if current is not None:
        found = resolve_loose_path(str(current))
        if found is not None:
            return found
        print(f"**** Warning: The {label} was not found.")
        explain_missing(str(current))
    return prompt_for_path(label, allowed_suffixes)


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


def resolve_sheet(path: pathlib.Path, sheet):
    if path.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
        return 0
    if sheet is not None:
        # "0" from the command line means the first sheet, not a sheet named "0"
        return int(sheet) if str(sheet).isdigit() else sheet
    if not (PROMPTED and INTERACTIVE):
        return 0
    try:
        # Read only the list of sheet names, not the data, so large files stay fast
        if path.suffix.lower() == ".xls":
            sheet_names = pandas.ExcelFile(path).sheet_names
        else:
            from openpyxl import load_workbook
            workbook = load_workbook(path, read_only=True)
            sheet_names = workbook.sheetnames
            workbook.close()
    except PermissionError:
        fail(permission_hint(path, "reading"))
    except Exception:
        return 0
    if len(sheet_names) <= 1:
        return 0
    print("The workbook has multiple sheets:")
    for number, name in enumerate(sheet_names):
        print(f"    {number}: {name}")
    while True:
        answer = input("Enter the sheet number to read [0]: ").strip()
        if not answer:
            return 0
        if answer.isdigit() and int(answer) < len(sheet_names):
            return int(answer)
        print("    Please enter one of the numbers listed.")


# ------------------------------------------------------------------------
# Rejoin command-line values that contain spaces
# ------------------------------------------------------------------------
input_text = join_arg_pieces(args.input)
prod_text = join_arg_pieces(args.prodExport)
output_text = join_arg_pieces(args.output)

args.input = pathlib.Path(input_text).expanduser() if input_text else None
args.prodExport = pathlib.Path(prod_text).expanduser() if prod_text else None
args.output = pathlib.Path(output_text).expanduser() if output_text else None
args.sheet = join_arg_pieces(args.sheet) or None


# ------------------------------------------------------------------------
# Fast Excel reader (python-calamine)
# Installs automatically on first use. If the install fails (for example,
# because a network or security policy blocks pip), the script falls back
# to openpyxl, which is slower but always works.
# ------------------------------------------------------------------------
def pandas_supports_calamine() -> bool:
    try:
        major, minor = (int(part) for part in pandas.__version__.split(".")[:2])
    except ValueError:
        return False
    return (major, minor) >= (2, 2)


def ensure_fast_excel_reader() -> bool:
    if not pandas_supports_calamine():
        print(f"**** Note: pandas {pandas.__version__} is too old for the fast Excel reader "
              "(needs 2.2 or newer), so the slower openpyxl reader will be used.\n"
              f"    To upgrade, run: {PY_CMD} -m pip install --upgrade pandas", flush=True)
        return False

    try:
        import python_calamine  # noqa: F401
        return True
    except ImportError:
        pass

    print("Fast Excel reader (python-calamine) not found; installing it now...", flush=True)
    try:
        result = subprocess.run(
            [sys.executable, "-m", "pip", "install", "--quiet", "python-calamine"],
            capture_output=True, text=True, timeout=300
        )
    except (subprocess.TimeoutExpired, OSError) as error:
        print(f"    Install did not complete ({error}). Using openpyxl instead.", flush=True)
        return False

    if result.returncode != 0:
        details = result.stderr.strip().splitlines()
        print("    Install failed. Using openpyxl instead.", flush=True)
        if details:
            print(f"    pip reported: {details[-1]}", flush=True)
        print(f"    To install it yourself, run: {PY_CMD} -m pip install python-calamine", flush=True)
        return False

    importlib.invalidate_caches()
    try:
        import python_calamine  # noqa: F401
        print("    Installed successfully.", flush=True)
        return True
    except ImportError:
        print("    Installed, but it will take effect on the next run. Using openpyxl for now.", flush=True)
        return False


# ------------------------------------------------------------------------
# Number formatting to match the production CSV's conventions
# ------------------------------------------------------------------------
def format_number_like_production(series: "pandas.Series") -> "pandas.Series":
    def fmt(value):
        if pandas.isna(value):
            return ""
        if isinstance(value, str):
            return value.strip()
        rounded = round(float(value), 6)
        if rounded == int(rounded):
            return str(int(rounded))
        text = f"{rounded:.6f}".rstrip("0").rstrip(".")
        return text
    return series.map(fmt)


# ------------------------------------------------------------------------
# Fix the Year/Month columns.
# The source file labels its last two columns "Year"/"Month" but (as of the
# August 2026 extract) the VALUES are swapped -- the "Year" column holds the
# month number (e.g. 8) and the "Month" column holds the year (e.g. 2026).
# We auto-detect this rather than assuming it's always swapped, so the script
# keeps working correctly if a future extract already has it right.
# ------------------------------------------------------------------------
def fix_year_month_columns(df: "pandas.DataFrame") -> "pandas.DataFrame":
    if "Year" not in df.columns or "Month" not in df.columns:
        print("**** Warning: Could not find both 'Year' and 'Month' columns to check/fix.")
        return df

    year_vals = pandas.to_numeric(df["Year"], errors="coerce")
    month_vals = pandas.to_numeric(df["Month"], errors="coerce")

    year_looks_like_month = year_vals.dropna().between(1, 12).all()
    month_looks_like_year = month_vals.dropna().gt(1900).all()

    if year_looks_like_month and month_looks_like_year:
        print("Detected swapped Year/Month columns -- correcting (Year<->Month).")
        df["Year"], df["Month"] = df["Month"].copy(), df["Year"].copy()
    else:
        print("Year/Month columns already look correct; no swap applied.")

    return df


def read_csv_any_encoding(path: pathlib.Path, label: str) -> "pandas.DataFrame":
    try:
        try:
            df = pandas.read_csv(path, dtype=dtype_dict_str, encoding="utf-8")
        except UnicodeDecodeError:
            print(f"**** Note: {label} is not UTF-8 encoded; retrying as latin-1.")
            df = pandas.read_csv(path, dtype=dtype_dict_str, encoding="latin-1")
    except PermissionError:
        fail(permission_hint(path, "reading"))
    return strip_column_names(df)


def load_input_file(path: pathlib.Path, sheet) -> "pandas.DataFrame":
    suffix = path.suffix.lower()

    if suffix == ".csv":
        print("Reading input CSV...", flush=True)
        return read_csv_any_encoding(path, "input CSV")

    elif suffix in (".xlsx", ".xlsm", ".xls"):
        use_fast_reader = ensure_fast_excel_reader()
        print("Reading Excel file (large files can take a few minutes)...", flush=True)
        read_start = datetime.now()
        raw = None
        try:
            if use_fast_reader:
                try:
                    raw = pandas.read_excel(path, sheet_name=sheet, engine="calamine")
                except PermissionError:
                    raise
                except Exception as error:
                    print(f"    Fast reader could not open the file ({error}); using openpyxl.", flush=True)
            if raw is None:
                fallback_engine = "openpyxl" if suffix != ".xls" else None
                raw = pandas.read_excel(path, sheet_name=sheet, engine=fallback_engine)
        except PermissionError:
            fail(permission_hint(path, "reading"))
        print(f"    Excel file read in {datetime.now() - read_start}.", flush=True)
        raw = strip_column_names(raw)

        print("Formatting numbers to match production...", flush=True)
        numeric_like_cols = raw.select_dtypes(include="number").columns
        for col in numeric_like_cols:
            raw[col] = format_number_like_production(raw[col])
        for col in raw.columns.difference(numeric_like_cols):
            raw[col] = raw[col].map(lambda v: "" if pandas.isna(v) else str(v).strip())
        return raw

    else:
        fail(f"**** Error: Unsupported input file type '{suffix}'. Expected .csv or .xlsx.")


# ------------------------------------------------------------------------
# Gather files and settings (prompting for anything not supplied)
# ------------------------------------------------------------------------
args.input = get_required_file(
    args.input, "new monthly data file (.xlsx or .csv)",
    (".xlsx", ".xlsm", ".xls", ".csv")
)
args.prodExport = get_required_file(
    args.prodExport, "production CSV file",
    (".csv",)
)

args.sheet = resolve_sheet(args.input, args.sheet)

default_output = pathlib.Path(f"aca-federal-upper-limits-{startTime.strftime('%m%d%Y')}.csv")
if args.output is None:
    if PROMPTED and INTERACTIVE:
        prompt_text = f"\nOutput file path [press Enter for {default_output.resolve()}]: "
        raw = clean_path_text(input(prompt_text))
        args.output = pathlib.Path(raw).expanduser() if raw else default_output
        if args.output.suffix == "":
            args.output = args.output.with_suffix(".csv")
    else:
        args.output = default_output
        print(f"No output path given; using default: {args.output.resolve()}")

if args.dedupe is None:
    if PROMPTED and INTERACTIVE:
        args.dedupe = ask_yes_no("Drop exact-duplicate rows from the combined output?")
    else:
        args.dedupe = False


# ------------------------------------------------------------------------
# Main pipeline
# ------------------------------------------------------------------------
inputDataFrame = load_input_file(args.input, args.sheet)
inputDataFrame = fix_year_month_columns(inputDataFrame)

print("Input file contains ", len(inputDataFrame), " rows.", flush=True)

# ---- Load production file ----
print("Reading production CSV...", flush=True)
prodDataFrame = read_csv_any_encoding(args.prodExport, "production CSV")
print("Production file contains ", len(prodDataFrame), " rows.", flush=True)

# ---- Validate columns line up ----
input_cols = list(inputDataFrame.columns)
prod_cols = list(prodDataFrame.columns)

if set(input_cols) != set(prod_cols):
    only_in_input = set(input_cols) - set(prod_cols)
    only_in_prod = set(prod_cols) - set(input_cols)
    print("**** Error: Column mismatch between input and production files.")
    if only_in_input:
        print("    Columns only in input: ", sorted(only_in_input))
    if only_in_prod:
        print("    Columns only in production: ", sorted(only_in_prod))
    fail("Stopping without writing output.")

inputDataFrame = inputDataFrame[prod_cols]

# ---- Append input onto production ----
print("Combining files...", flush=True)
combinedDataFrame = pandas.concat([prodDataFrame, inputDataFrame], ignore_index=True)

if args.dedupe:
    before = len(combinedDataFrame)
    combinedDataFrame = combinedDataFrame.drop_duplicates()
    print(f"Removed {before - len(combinedDataFrame)} exact-duplicate row(s).")

# ---- Write output ----
output_path = args.output.resolve()
print(f"Writing output to {output_path}...", flush=True)
try:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    combinedDataFrame.to_csv(output_path, index=False)
except PermissionError:
    fail(permission_hint(output_path, "writing"))

print("Done. ", len(combinedDataFrame), " rows written to ", output_path, flush=True)

endTime = datetime.now()
print("Total processing time: ", endTime - startTime)

if PROMPTED and INTERACTIVE:
    input("Press Enter to close...")
