"""XLSX -> DCL splitter, compatible with the Cpk and Gage R&R builders.

Python 3.9+; pandas and openpyxl. Run --help for options.
No tolerance calculation or chromaticity splitting is performed here.
"""
import argparse
import os
import re
import sys
import tempfile
import traceback
from pathlib import Path
from dataclasses import dataclass

ROOT = (Path(sys.executable) if getattr(sys, "frozen", False)
        else Path(__file__)).resolve().parent
HEADER = (
    "placeholder,placeholder,placeholder,placeholder,placeholder,placeholder,"
    "placeholder,placeholder,placeholder,placeholder,,placeholder,placeholder,placeholder,placeholder,"
    "placeholder,placeholder,placeholder,,,placeholder,placeholder,placeholder"
)
TARGET_DCL_FILES_PER_SHEET = 50
COLUMNS = ("SORSZAM", "DATUM", "FOLYAMATSZAM", "ALLOMASNEV",
           "MI", "MENNYI", "ALSO", "FELSO")
DEBUG = True


def log(msg):
    if DEBUG:
        print(f"[DEBUG] {msg}")


@dataclass
class PlannedFile:
    path: Path
    content: str
    count: int
    signature: tuple


def split_name_and_nominal(text):
    text = str(text).strip()
    match = re.fullmatch(r"(.*)\(([^()]*)\)\s*", text)
    if match:
        return match[1].strip(), match[2].strip()
    return text, "nom_nom"


def safe_filename(text):
    text = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", str(text).strip())
    text = text.rstrip(" .")
    if not text or text in (".", ".."):
        raise ValueError("Empty or invalid Windows filename component")
    if re.fullmatch(r"CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]",
                    text.split(".")[0], re.I):
        text = "_" + text
    return text


def build_dcl_filename(pd, rows, serial_col, date_col):
    serials = rows[serial_col].drop_duplicates()
    dates = rows[date_col].drop_duplicates()
    if len(serials) != 1 or not str(serials.iloc[0]).strip():
        raise ValueError("DCL group must contain exactly one nonempty serial number")
    serial = safe_filename(serials.iloc[0])
    if len(dates) != 1 or not str(dates.iloc[0]).strip():
        raise ValueError(f"Serial {serial}: ambiguous or empty DATUM")
    try:
        timestamp = pd.Timestamp(dates.iloc[0])
    except (ValueError, TypeError, OverflowError) as exc:
        raise ValueError(f"Serial {serial}: invalid DATUM {dates.iloc[0]!r}") from exc
    if pd.isna(timestamp) or timestamp.tzinfo is not None:
        raise ValueError(f"Serial {serial}: unsupported DATUM {dates.iloc[0]!r}")
    fractional_ns = timestamp.microsecond * 1000 + timestamp.nanosecond
    fraction = f"{fractional_ns:09d}"
    fraction = fraction[:3] if fractional_ns % 1000000 == 0 else fraction.rstrip("0")
    date = timestamp.strftime("%Y-%m-%d_%H-%M-%S") + "." + fraction
    return f"{serial}__{date}.dcl"


def synthetic_name(path):
    name=path.stem.casefold()
    return any(s in name for s in ("synthetic_test_only", "synthetic test only", "synthetic-test-only"))

def choose_input(root, explicit):
    if explicit is not None:
        source = explicit.resolve()
    else:
        matches = [p for p in root.iterdir()
                   if p.is_file() and p.suffix.lower() == ".xlsx"
                   and "src" in p.name.casefold() and not p.name.startswith("~$") and not synthetic_name(p)]
        if not matches:
            raise FileNotFoundError(f"No Excel file containing 'src' found in {root}")
        matches.sort(key=lambda p: (p.stat().st_mtime_ns, p.name.casefold(), p.name),
                     reverse=True)
        for candidate in matches:
            log(f"Source candidate: {candidate.name}")
        source = matches[0]
        if len(matches) > 1:
            print(f"WARNING: {len(matches)} source workbooks; using newest: {source.name}")
    if not source.is_file() or source.suffix.lower() != ".xlsx":
        raise FileNotFoundError(f"Expected an existing .xlsx source: {source}")
    if synthetic_name(source):
        raise ValueError("Synthetic report copies are not valid Tracey source files.")
    return source


def prepare_sheet(pd, df, sheet_name, folder, target):
    print("\n" + "=" * 70)
    print(f"WORKSHEET: {sheet_name}")
    log(f"Rows read: {len(df)}")
    if df.empty:
        print("Empty worksheet; skipped.")
        return [], 0
    actual = tuple(str(c).strip().upper() for c in df.columns[:8])
    if actual != COLUMNS:
        raise ValueError(f"{sheet_name}: expected columns A:H {COLUMNS!r}; got {actual!r}")
    for i, col in enumerate(df.columns):
        log(f"Column {i+1}: {col}")
    df = df.iloc[:, :8].copy()
    df.columns = COLUMNS
    # Ignore truly blank rows only. A populated row without a serial is an error.
    blank = df.apply(lambda col: col.str.strip().eq("")).all(axis=1)
    if blank.any():
        log(f"Fully blank rows skipped: {int(blank.sum())}")
    df = df.loc[~blank].copy()
    if df.empty:
        print("No populated records; skipped.")
        return [], 0
    for col in ("SORSZAM", "DATUM"):
        invalid = df[col].str.strip().eq("")
        if invalid.any():
            raise ValueError(f"{sheet_name}, source row {df.index[invalid][0]+2}: empty {col}")
    candidates = [
        ("SORSZAM", ["SORSZAM"]),
        ("SORSZAM+DATUM", ["SORSZAM", "DATUM"]),
        ("SORSZAM+FOLYAMATSZAM", ["SORSZAM", "FOLYAMATSZAM"]),
        ("SORSZAM+DATUM+FOLYAMATSZAM", ["SORSZAM", "DATUM", "FOLYAMATSZAM"]),
    ]
    counts = [len(df[cols].drop_duplicates()) for _, cols in candidates]
    # The target is informational, never a reason to merge distinct test runs.
    # A coarser grouping is safe only when it has as many groups as the full key.
    valid = [i for i, count in enumerate(counts) if count == counts[-1]]
    for i, ((label, _), count) in enumerate(zip(candidates, counts)):
        log(f"{label}: {count} groups" + ("" if i in valid else " (would merge runs; not eligible)"))
    chosen = min(valid, key=lambda i: (abs(counts[i]-target), i))
    label, cols = candidates[chosen]
    print(f"Selected grouping: {label}; {counts[chosen]} files (target {target})")
    if counts[chosen] != target:
        print("WARNING: actual sample count differs from target; no samples dropped or fabricated.")
    groups = df.groupby(cols[0] if len(cols) == 1 else cols, sort=True, dropna=False)
    planned = []
    seen = set()
    for _, rows in groups:
        filename = build_dcl_filename(pd, rows, "SORSZAM", "DATUM")
        key = filename.casefold()
        if key in seen:
            raise ValueError(f"{sheet_name}: duplicate filename {filename}; "
                             "multiple test runs share serial and date. Resolve at source.")
        seen.add(key)
        lines = [HEADER]
        sig = []
        for row in rows.itertuples(index=True, name=None):
            index, _, _, _, _, name, value, lower, upper = row
            what, nominal = split_name_and_nominal(name)
            fields = (what, str(value).strip(), nominal, str(lower).strip(), str(upper).strip())
            if not what or any(any(ch in field for ch in ',\"\r\n\x00') for field in fields):
                raise ValueError(f"{sheet_name}, source row {index+2}, {filename}: "
                                 "empty characteristic name or unrepresentable DCL field "
                                 "(comma, quote, newline or NUL)")
            lines.append(" 0, " + ", ".join(fields))
            sig.append((fields[0], fields[2], fields[3], fields[4]))
        planned.append(PlannedFile(folder / filename, "\n".join(lines), len(rows), tuple(sig)))
        log(f"Validated: {filename} | {len(rows)} records")
    if sum(f.count for f in planned) != len(df):
        raise RuntimeError(f"{sheet_name}: internal row count mismatch")
    ordered = sorted(planned, key=lambda f: (f.path.name.casefold(), f.path.name))
    ref = ordered[0]
    matches = sum(f.signature == ref.signature for f in ordered)
    log(f"First DCL reference (raw): {ref.path.name}")
    log(f"Matching raw signatures: {matches}/{len(ordered)}")
    if matches != len(ordered):
        print(f"WARNING: {len(ordered)-matches} DCLs differ from the first raw signature; "
              "all are retained here. The Cpk builder performs its own filtering.")
    print(f"Validated {len(planned)} DCLs, {len(df)} source records.")
    return planned, len(df)


def validate_existing(output, planned):
    expected = {str(f.path.relative_to(output)).casefold(): f.path for f in planned}
    seen = set()
    existing = 0
    for path in output.rglob("*"):
        if not path.is_file() or path.suffix.lower() != ".dcl":
            continue
        key = str(path.relative_to(output)).casefold()
        if key not in expected or key in seen or path != expected[key]:
            raise FileExistsError(f"Unexpected or differently cased DCL: {path}. "
                                  "Move the old output folder before running again.")
        seen.add(key)
        existing += 1
    if existing:
        print(f"WARNING: {existing} existing DCLs will be replaced with raw source records "
              "during a normal run. Re-run the chroma splitter and builders afterwards.")
    return existing


def atomic_write(path, content):
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp = tempfile.mkstemp(prefix=".dcl_", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(content)
        os.replace(temp, path)
    finally:
        if os.path.exists(temp):
            os.unlink(temp)


def main(argv=None):
    global DEBUG
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--input", type=Path, help="Explicit .xlsx source; default newest *src*.xlsx")
    parser.add_argument("--output", type=Path, help="Default: root/dcl__output")
    parser.add_argument("--target", type=int, default=TARGET_DCL_FILES_PER_SHEET,
                        help="Expected count for reporting; never merges or drops samples")
    parser.add_argument("--check", action="store_true", help="Validate only, no files written")
    parser.add_argument("--quiet", action="store_true", help="Suppress [DEBUG] messages")
    parser.add_argument("--no-pause", action="store_true", help="Do not wait for Enter on exit")
    args = parser.parse_args(argv)
    DEBUG = not args.quiet
    if args.target < 1:
        parser.error("--target must be positive")
    import pandas as pd
    root = args.root.resolve()
    if not root.is_dir():
        raise FileNotFoundError(f"Root directory not found: {root}")
    output = args.output.resolve() if args.output else root / "dcl__output"
    print("="*70 + "\nDCL GENERATOR - XLSX TO DCL\n" + "="*70)
    log(f"ROOT         = {root}")
    log(f"OUTPUT       = {output}")
    log(f"FROZEN       = {getattr(sys, 'frozen', False)}")
    source = choose_input(root, args.input)
    print(f"Using: {source}")
    planned = []
    total_records = 0
    sheet_names = set()
    with pd.ExcelFile(source, engine="openpyxl") as xls:
        if any(name.casefold()=="synthetic test audit" for name in xls.sheet_names):
            raise ValueError("Synthetic report copy; DCL export is blocked.")
        print(f"Worksheets found: {len(xls.sheet_names)}")
        for sheet_name in xls.sheet_names:
            folder_name = safe_filename(sheet_name)
            key = folder_name.casefold()
            if key in sheet_names:
                raise ValueError(f"Worksheet folder name collision: {sheet_name}")
            sheet_names.add(key)
            df = pd.read_excel(xls, sheet_name=sheet_name, dtype=str,
                               keep_default_na=False)
            files, count = prepare_sheet(pd, df, sheet_name, output/folder_name, args.target)
            planned.extend(files)
            total_records += count
    if not planned:
        raise ValueError("No DCL records found in source workbook")
    validate_existing(output, planned)
    print("\n" + "="*70)
    print(f"Preflight passed: {len(planned)} files, {total_records} records")
    if not args.check:
        for i, item in enumerate(planned, 1):
            atomic_write(item.path, item.content)
            log(f"Written {i}/{len(planned)}: {item.path.relative_to(output)}")
    else:
        print("CHECK ONLY: no DCL files written.")
    print("="*70)
    print("FINISHED")
    print(f"Output folder: {output}")
    print(f"Total DCL files {'validated' if args.check else 'written'}: {len(planned)}")
    print(f"Total measurement records: {total_records}")
    print("="*70)
    return 0


def entrypoint():
    exit_code = 0
    try:
        exit_code = main()
    except SystemExit as exc:
        exit_code = exc.code
    except Exception as exc:
        print("\n" + "="*70 + "\nFATAL ERROR\n" + "="*70, flush=True)
        print(f"Type    : {type(exc).__name__}", flush=True)
        print(f"Message : {exc}", flush=True)
        traceback.print_exc()
        exit_code = 1
    finally:
        if "--no-pause" not in sys.argv and (
                getattr(sys, "frozen", False) or
                (sys.stdin is not None and sys.stdin.isatty())):
            try:
                input("\nPress ENTER to exit...")
            except (EOFError, KeyboardInterrupt):
                pass
    return exit_code


if __name__ == "__main__":
    sys.exit(entrypoint())
